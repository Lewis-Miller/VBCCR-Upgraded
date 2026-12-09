VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LvwListSubItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private ShadowListItem As LvwListItem
Private PropIndex As Long
Private PropPtr As Long
Private PropSubItemIndex As Long
Private PropSubItemID As Long

Private Function ShadowListView() As ListView
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowListView, ShadowObjectPointer
End Function

Friend Property Get FParentListItem() As LvwListItem
Set FParentListItem = ShadowListItem
End Property

Private Function IsValid() As Boolean
If ShadowObjectPointer <> 0 And Not ShadowListItem Is Nothing Then
    If ShadowListItem.IsAttached Then
        IsValid = ShadowListItem.FListSubItemVerify(PropSubItemID, PropSubItemIndex)
    End If
End If
End Function

Friend Sub FInit(ByVal ObjectPointer As Long, ByVal ListItem As LvwListItem, ByVal Index As Long, ByVal Ptr As Long, ByVal SubItemIndex As Long, ByVal SubItemID As Long)
ShadowObjectPointer = ObjectPointer
Set ShadowListItem = ListItem
PropIndex = Index
PropPtr = Ptr
PropSubItemIndex = SubItemIndex
PropSubItemID = SubItemID
End Sub

Public Property Get Index() As Long
Attribute Index.VB_Description = "Returns the index in the collection of the list sub item."
If Not IsValid() Then Exit Property
Index = PropSubItemIndex
End Property

Public Property Get Key() As String
Attribute Key.VB_Description = "Returns/sets the key used in the collection."
If Not IsValid() Then Exit Property
Key = ShadowListItem.FListSubItemProp(PropSubItemIndex, 1)
End Property

Public Property Let Key(ByVal Value As String)
If Not IsValid() Then Exit Property
ShadowListItem.FListSubItemChangeKey PropSubItemIndex, Value
End Property

Public Property Get Tag() As Variant
Attribute Tag.VB_Description = "Stores any extra data needed for your program."
If Not IsValid() Then
    Tag = vbNullString
    Exit Property
End If
If IsEmpty(ShadowListItem.FListSubItemProp(PropSubItemIndex, 2)) Then
    Tag = vbNullString
ElseIf IsObject(ShadowListItem.FListSubItemProp(PropSubItemIndex, 2)) Then
    Set Tag = ShadowListItem.FListSubItemProp(PropSubItemIndex, 2)
Else
    Tag = ShadowListItem.FListSubItemProp(PropSubItemIndex, 2)
End If
End Property

Public Property Let Tag(ByVal Value As Variant)
If Not IsValid() Then Exit Property
ShadowListItem.FListSubItemProp(PropSubItemIndex, 2) = Value
End Property

Public Property Set Tag(ByVal Value As Variant)
If Not IsValid() Then Exit Property
Dim Obj As ListView
Set Obj = ShadowListView()
If Not Value Is Nothing Then
    If Value Is Me Or Value Is ShadowListItem Then Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
    If TypeOf Value Is LvwListSubItems Then
        Dim SubItemsRef As LvwListSubItems
        Set SubItemsRef = Value
        If SubItemsRef.FParentListItem Is ShadowListItem Then Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
    ElseIf TypeOf Value Is LvwListSubItem Then
        Dim SubItemRef As LvwListSubItem
        Set SubItemRef = Value
        If SubItemRef.FParentListItem Is ShadowListItem Then Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
    End If
    If Not Obj Is Nothing Then
        If Value Is Obj Or Value Is Obj.FExtender Or Value Is Obj.ListItems Then
            Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
        End If
    End If
End If
Set ShadowListItem.FListSubItemProp(PropSubItemIndex, 2) = Value
End Property

Public Property Get Text() As String
Attribute Text.VB_Description = "Returns/sets the text of the list sub item."
Attribute Text.VB_UserMemId = 0
If Not IsValid() Then Exit Property
Text = ShadowListItem.FListSubItemProp(PropSubItemIndex, 3)
End Property

Public Property Let Text(ByVal Value As String)
If Not IsValid() Then Exit Property
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If Obj.FListItemVerify(PropPtr, PropIndex) = True Then
    ShadowListItem.FListSubItemProp(PropSubItemIndex, 3) = Value
    Obj.FListItemText(PropIndex, PropSubItemIndex) = Value
End If
End Property

Public Property Get ReportIcon() As Variant
Attribute ReportIcon.VB_Description = "Returns/sets the index or key of a report icon in an associated image list control."
If Not IsValid() Then
    ReportIcon = 0
    Exit Property
End If
Dim Value As Variant
Value = ShadowListItem.FListSubItemProp(PropSubItemIndex, 4)
If IsEmpty(Value) Then
    ReportIcon = 0
Else
    ReportIcon = Value
End If
End Property

Public Property Let ReportIcon(ByVal Value As Variant)
If Not IsValid() Then Exit Property
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If Obj.FListItemVerify(PropPtr, PropIndex) = True Then
    Dim LngValue As Long
    Call ComCtlsImlListImageIndex(Obj, Obj.SmallIcons, Value, LngValue)
    ShadowListItem.FListSubItemProp(PropSubItemIndex, 4) = Value
    ShadowListItem.FListSubItemProp(PropSubItemIndex, 5) = LngValue
    Obj.FListItemRedraw PropIndex
End If
End Property

Public Property Get ReportIconIndex() As Long
Attribute ReportIconIndex.VB_Description = "Returns the index of a report icon in an associated image list control."
If Not IsValid() Then Exit Property
ReportIconIndex = ShadowListItem.FListSubItemProp(PropSubItemIndex, 5)
End Property

Public Property Get Bold() As Boolean
Attribute Bold.VB_Description = "Returns/sets a value that determines whether the text is displayed with a bold font or not."
If Not IsValid() Then Exit Property
Bold = ShadowListItem.FListSubItemProp(PropSubItemIndex, 6)
End Property

Public Property Let Bold(ByVal Value As Boolean)
If Not IsValid() Then Exit Property
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If Obj.FListItemVerify(PropPtr, PropIndex) = True Then
    ShadowListItem.FListSubItemProp(PropSubItemIndex, 6) = Value
    Obj.FListItemRedraw PropIndex
End If
End Property

Public Property Get ForeColor() As OLE_COLOR
Attribute ForeColor.VB_Description = "Returns/sets the foreground color used to display text and graphics in an object."
If Not IsValid() Then Exit Property
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
ForeColor = ShadowListItem.FListSubItemProp(PropSubItemIndex, 7)
If ForeColor = -1 Then ForeColor = Obj.ForeColor
End Property

Public Property Let ForeColor(ByVal Value As OLE_COLOR)
If Not IsValid() Then Exit Property
Dim Obj As ListView
Set Obj = ShadowListView()
If Obj Is Nothing Then Exit Property
If Obj.FListItemVerify(PropPtr, PropIndex) = True Then
    ShadowListItem.FListSubItemProp(PropSubItemIndex, 7) = Value
    Obj.FListItemRedraw PropIndex
End If
End Property

Public Property Get ToolTipText() As String
Attribute ToolTipText.VB_Description = "Returns/sets the tool tip text of the list sub item. Requires that the show info tips property is set to true."
If Not IsValid() Then Exit Property
ToolTipText = ShadowListItem.FListSubItemProp(PropSubItemIndex, 8)
End Property

Public Property Let ToolTipText(ByVal Value As String)
If Not IsValid() Then Exit Property
ShadowListItem.FListSubItemProp(PropSubItemIndex, 8) = Value
End Property
