VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LvwGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropIndex As Long, PropKey As String, PropID As Long
Private PropTag As Variant
Private PropIcon As Variant, PropIconIndex As Long

Private Function ShadowListView() As ListView
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowListView, ShadowObjectPointer
End Function

Friend Sub FInit(ByVal ObjectPointer As Long, ByVal Key As String)
ShadowObjectPointer = ObjectPointer
PropKey = Key
End Sub

Friend Property Get IsAttached() As Boolean
IsAttached = CBool(ShadowObjectPointer <> 0 And PropID <> 0)
End Property

Friend Function IsAttachedTo(ByVal OwnerPtr As Long) As Boolean
If OwnerPtr <> 0 And ShadowObjectPointer = OwnerPtr And PropID <> 0 Then IsAttachedTo = True
End Function

Friend Sub FDetach()
ShadowObjectPointer = 0
PropIndex = 0
PropID = 0
End Sub

Friend Property Let FKey(ByVal Value As String)
PropKey = Value
End Property

Public Property Get Index() As Long
Attribute Index.VB_Description = "Returns the index in the collection of the group."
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
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.Groups.FChangeKey PropIndex, PropKey, Value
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
Dim Obj As ListView
Set Obj = ShadowListView()
If Not Value Is Nothing Then
    If Value Is Me Then Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
    If Not Obj Is Nothing Then
        If Value Is Obj Or Value Is Obj.FExtender Or Value Is Obj.Groups Then
            Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
        End If
    End If
End If
Set PropTag = Value
End Property

Public Property Get ID() As Long
Attribute ID.VB_Description = "Returns an internal identification of this group."
ID = PropID
End Property

Friend Property Let ID(ByVal Value As Long)
PropID = Value
End Property

Public Property Get Header() As String
Attribute Header.VB_Description = "Returns/sets the header text for the group. Requires comctl32.dll version 6.0 or higher."
Attribute Header.VB_UserMemId = 0
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Header = Obj.FGroupHeader(PropID)
End Property

Public Property Let Header(ByVal Value As String)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupHeader(PropID) = Value
End Property

Public Property Get HeaderAlignment() As LvwGroupHeaderAlignmentConstants
Attribute HeaderAlignment.VB_Description = "Returns/sets the alignment of the group header text. Requires comctl32.dll version 6.0 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
HeaderAlignment = Obj.FGroupHeaderAlignment(PropID)
End Property

Public Property Let HeaderAlignment(ByVal Value As LvwGroupHeaderAlignmentConstants)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupHeaderAlignment(PropID) = Value
End Property

Public Property Get Footer() As String
Attribute Footer.VB_Description = "Returns/sets the footer text for the group. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Footer = Obj.FGroupFooter(PropID)
End Property

Public Property Let Footer(ByVal Value As String)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupFooter(PropID) = Value
End Property

Public Property Get FooterAlignment() As LvwGroupFooterAlignmentConstants
Attribute FooterAlignment.VB_Description = "Returns/sets the alignment of the group footer text. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
FooterAlignment = Obj.FGroupFooterAlignment(PropID)
End Property

Public Property Let FooterAlignment(ByVal Value As LvwGroupFooterAlignmentConstants)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupFooterAlignment(PropID) = Value
End Property

Public Property Get Hint() As String
Attribute Hint.VB_Description = "Returns/sets the text displayed as a hint below the header for the group. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Hint = Obj.FGroupHint(PropID)
End Property

Public Property Let Hint(ByVal Value As String)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupHint(PropID) = Value
End Property

Public Property Get Link() As String
Attribute Link.VB_Description = "Returns/sets the link text for the group. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Link = Obj.FGroupLink(PropID)
End Property

Public Property Let Link(ByVal Value As String)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupLink(PropID) = Value
End Property

Public Property Get SubsetLink() As String
Attribute SubsetLink.VB_Description = "Returns/sets the subset link text for the group. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
SubsetLink = Obj.FGroupSubsetLink(PropID)
End Property

Public Property Let SubsetLink(ByVal Value As String)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupSubsetLink(PropID) = Value
End Property

Public Property Get Collapsible() As Boolean
Attribute Collapsible.VB_Description = "Returns/sets a value that determines whether the group can be collapsed or not. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Collapsible = Obj.FGroupCollapsible(PropID)
End Property

Public Property Let Collapsible(ByVal Value As Boolean)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupCollapsible(PropID) = Value
End Property

Public Property Get Collapsed() As Boolean
Attribute Collapsed.VB_Description = "Returns/sets a value that determines whether the group is collapsed or not. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Collapsed = Obj.FGroupCollapsed(PropID)
End Property

Public Property Let Collapsed(ByVal Value As Boolean)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupCollapsed(PropID) = Value
End Property

Public Property Get ShowHeader() As Boolean
Attribute ShowHeader.VB_Description = "Returns/sets a value that determines whether the group displays a header or not. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
ShowHeader = Obj.FGroupShowHeader(PropID)
End Property

Public Property Let ShowHeader(ByVal Value As Boolean)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupShowHeader(PropID) = Value
End Property

Public Property Get Selected() As Boolean
Attribute Selected.VB_Description = "Returns/sets a value that determines whether the group is selected or not. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Selected = Obj.FGroupSelected(PropID)
End Property

Public Property Let Selected(ByVal Value As Boolean)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupSelected(PropID) = Value
End Property

Public Property Get Subseted() As Boolean
Attribute Subseted.VB_Description = "Returns/sets a value that determines whether the group displays only a portion of its items or not. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Subseted = Obj.FGroupSubseted(PropID)
End Property

Public Property Let Subseted(ByVal Value As Boolean)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupSubseted(PropID) = Value
End Property

Public Property Get SubsetLinkSelected() As Boolean
Attribute SubsetLinkSelected.VB_Description = "Returns/sets a value that determines whether the subset link of the group is selected or not. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
SubsetLinkSelected = Obj.FGroupSubsetLinkSelected(PropID)
End Property

Public Property Let SubsetLinkSelected(ByVal Value As Boolean)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Obj.FGroupSubsetLinkSelected(PropID) = Value
End Property

Public Property Get Icon() As Variant
Attribute Icon.VB_Description = "Returns/sets the index or key of an icon in an associated image list control. Requires comctl32.dll version 6.1 or higher."
If IsEmpty(PropIcon) Then
    Icon = 0
Else
    Icon = PropIcon
End If
End Property

Public Property Let Icon(ByVal Value As Variant)
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Call ComCtlsImlListImageIndex(Obj, Obj.GroupIcons, Value, PropIconIndex)
PropIcon = Value
Obj.FGroupIcon(PropID) = PropIconIndex
End Property

Public Property Get IconIndex() As Long
Attribute IconIndex.VB_Description = "Returns the index of an icon in an associated image list control."
IconIndex = PropIconIndex
End Property

Public Property Get Position() As Long
Attribute Position.VB_Description = "Returns the current position of the group. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Position = Obj.FGroupPosition(PropID)
End Property

Public Property Let Position(ByVal Value As Long)
Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get Left() As Single
Attribute Left.VB_Description = "Returns the distance between the internal left edge of an object and the left edge of its container. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Left = Obj.FGroupLeft(PropID)
End Property

Public Property Let Left(ByVal Value As Single)
Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get Top() As Single
Attribute Top.VB_Description = "Returns the distance between the internal top edge of an object and the top edge of its container. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Top = Obj.FGroupTop(PropID)
End Property

Public Property Let Top(ByVal Value As Single)
Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get Width() As Single
Attribute Width.VB_Description = "Returns the width of the group. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Width = Obj.FGroupWidth(PropID)
End Property

Public Property Let Width(ByVal Value As Single)
Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get Height() As Single
Attribute Height.VB_Description = "Returns the height of the group. Requires comctl32.dll version 6.1 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
Height = Obj.FGroupHeight(PropID)
End Property

Public Property Let Height(ByVal Value As Single)
Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get ListItemIndices() As Collection
Attribute ListItemIndices.VB_Description = "Returns a reference to a collection containing the indexes to the list items referring to this group. Requires comctl32.dll version 6.0 or higher."
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then
    Set ListItemIndices = New Collection
    Exit Property
End If
Set ListItemIndices = Obj.FGroupListItemIndices(PropID)
End Property
