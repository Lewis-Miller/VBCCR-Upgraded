VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SbrPanel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ShadowObjectPointer As Long
Private PropIndex As Long, PropKey As String
Private PropTag As Variant

Private Function ShadowStatusBar() As StatusBar
If ShadowObjectPointer <> 0 Then ComCtlsPtrToShadowObj ShadowStatusBar, ShadowObjectPointer
End Function

Friend Sub FInit(ByVal Object As StatusBar, ByVal Key As String)
ShadowObjectPointer = ObjPtr(Object)
PropKey = Key
End Sub

Friend Sub FDetach()
ShadowObjectPointer = 0
PropIndex = 0
End Sub

Private Function IsAttached() As Boolean
IsAttached = CBool(ShadowObjectPointer <> 0 And PropIndex > 0)
End Function

Public Property Get Index() As Long
Attribute Index.VB_Description = "Returns the index in the collection of the panel."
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
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.Panels.FChangeKey PropIndex, PropKey, Value
End If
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
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then
        If Value Is Obj Or Value Is Obj.FExtender Then
            Err.Raise Number:=35700, Description:="Circular object referencing is not allowed"
            Exit Property
        End If
    End If
End If
Set PropTag = Value
End Property

Public Property Get Text() As String
Attribute Text.VB_Description = "Returns/sets the text of the panel."
Attribute Text.VB_UserMemId = 0
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Text = Obj.FPanelText(PropIndex)
End If
End Property

Public Property Let Text(ByVal Value As String)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelText(PropIndex) = Value
End If
End Property

Public Property Get ToolTipText() As String
Attribute ToolTipText.VB_Description = "Returns/sets the tool tip text of the panel. Requires that the show tips property is set to true."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then ToolTipText = Obj.FPanelToolTipText(PropIndex)
End If
End Property

Public Property Let ToolTipText(ByVal Value As String)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelToolTipText(PropIndex) = Value
End If
End Property

Public Property Get Style() As SbrPanelStyleConstants
Attribute Style.VB_Description = "Returns/sets the style of the panel."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Style = Obj.FPanelStyle(PropIndex)
End If
End Property

Public Property Let Style(ByVal Value As SbrPanelStyleConstants)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelStyle(PropIndex) = Value
End If
End Property

Public Property Get Bevel() As SbrPanelBevelConstants
Attribute Bevel.VB_Description = "Returns/sets the bevel appearance of the panel."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Bevel = Obj.FPanelBevel(PropIndex)
End If
End Property

Public Property Let Bevel(ByVal Value As SbrPanelBevelConstants)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelBevel(PropIndex) = Value
End If
End Property

Public Property Get AutoSize() As SbrPanelAutoSizeConstants
Attribute AutoSize.VB_Description = "Returns/sets a value that allows the width of the panel to be automatically sized."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then AutoSize = Obj.FPanelAutoSize(PropIndex)
End If
End Property

Public Property Let AutoSize(ByVal Value As SbrPanelAutoSizeConstants)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelAutoSize(PropIndex) = Value
End If
End Property

Public Property Get Alignment() As SbrPanelAlignmentConstants
Attribute Alignment.VB_Description = "Returns/sets the alignment of the panel."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Alignment = Obj.FPanelAlignment(PropIndex)
End If
End Property

Public Property Let Alignment(ByVal Value As SbrPanelAlignmentConstants)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelAlignment(PropIndex) = Value
End If
End Property

Public Property Get DTFormat() As SbrPanelDTFormatConstants
Attribute DTFormat.VB_Description = "Returns/sets the date and time format of the panel."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then DTFormat = Obj.FPanelDTFormat(PropIndex)
End If
End Property

Public Property Let DTFormat(ByVal Value As SbrPanelDTFormatConstants)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelDTFormat(PropIndex) = Value
End If
End Property

Public Property Get ForeColor() As OLE_COLOR
Attribute ForeColor.VB_Description = "Returns/sets the foreground color used to display text and graphics in an object."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then ForeColor = Obj.FPanelForeColor(PropIndex)
End If
End Property

Public Property Let ForeColor(ByVal Value As OLE_COLOR)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelForeColor(PropIndex) = Value
End If
End Property

Public Property Get MinWidth() As Single
Attribute MinWidth.VB_Description = "Returns/sets the minimum width of the panel."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then MinWidth = Obj.FPanelMinWidth(PropIndex)
End If
End Property

Public Property Let MinWidth(ByVal Value As Single)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelMinWidth(PropIndex) = Value
End If
End Property

Public Property Get Picture() As IPictureDisp
Attribute Picture.VB_Description = "Returns/sets the picture of the panel."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Set Picture = Obj.FPanelPicture(PropIndex)
End If
End Property

Public Property Let Picture(ByVal Value As IPictureDisp)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelPicture(PropIndex) = Value
End If
End Property

Public Property Set Picture(ByVal Value As IPictureDisp)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Set Obj.FPanelPicture(PropIndex) = Value
End If
End Property

Public Property Get Enabled() As Boolean
Attribute Enabled.VB_Description = "Returns/sets a value that determines whether the panel text appears as enabled or not."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Enabled = Obj.FPanelEnabled(PropIndex)
End If
End Property

Public Property Let Enabled(ByVal Value As Boolean)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelEnabled(PropIndex) = Value
End If
End Property

Public Property Get Visible() As Boolean
Attribute Visible.VB_Description = "Returns/sets a value that determines whether the panel is visible or not."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Visible = Obj.FPanelVisible(PropIndex)
End If
End Property

Public Property Let Visible(ByVal Value As Boolean)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelVisible(PropIndex) = Value
End If
End Property

Public Property Get Bold() As Boolean
Attribute Bold.VB_Description = "Returns/sets a value that determines whether the text is displayed with a bold font or not."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Bold = Obj.FPanelBold(PropIndex)
End If
End Property

Public Property Let Bold(ByVal Value As Boolean)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelBold(PropIndex) = Value
End If
End Property

Public Property Get Left() As Single
Attribute Left.VB_Description = "Returns the distance between the internal left edge of an object and the left edge of its container."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Left = Obj.FPanelLeft(PropIndex)
End If
End Property

Public Property Let Left(ByVal Value As Single)
Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get Width() As Single
Attribute Width.VB_Description = "Returns/sets the width of the panel."
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Width = Obj.FPanelWidth(PropIndex)
End If
End Property

Public Property Let Width(ByVal Value As Single)
If IsAttached() = True Then
    Dim Obj As StatusBar
    Set Obj = ShadowStatusBar
    If Not Obj Is Nothing Then Obj.FPanelWidth(PropIndex) = Value
End If
End Property
