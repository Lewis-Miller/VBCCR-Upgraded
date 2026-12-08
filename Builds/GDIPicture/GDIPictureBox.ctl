VERSION 5.00
Begin VB.UserControl GDIPictureBox 
   Alignable       =   -1  'True
   AutoRedraw      =   0   'False
   BorderStyle     =   0  'None
   CanGetFocus     =   0   'False
   ClientHeight    =   1800
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   PropertyPages   =   "GDIPictureBox.ctx":0000
   ScaleHeight     =   120
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   160
   ToolboxBitmap   =   "GDIPictureBox.ctx":002D
End
Attribute VB_Name = "GDIPictureBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Event Click()
Attribute Click.VB_Description = "Occurs when the user presses and then releases a mouse button over an object."
Attribute Click.VB_UserMemId = -600
Public Event DblClick()
Attribute DblClick.VB_Description = "Occurs when the user presses and then releases a mouse button and then presses and releases it again over an object."
Attribute DblClick.VB_UserMemId = -601
Public Event PictureChanged()
Attribute PictureChanged.VB_Description = "Occurs when the assigned GDIPicture changes or is cleared."
Public Event ContextMenu(ByVal X As Single, ByVal Y As Single)
Attribute ContextMenu.VB_Description = "Occurs when the user clicked the right mouse button or types SHIFT + F10."
Public Event MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Attribute MouseDown.VB_Description = "Occurs when the user presses the mouse button while an object has the focus."
Attribute MouseDown.VB_UserMemId = -605
Public Event MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Attribute MouseMove.VB_Description = "Occurs when the user moves the mouse."
Attribute MouseMove.VB_UserMemId = -606
Public Event MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
Attribute MouseUp.VB_Description = "Occurs when the user releases the mouse button while an object has the focus."
Attribute MouseUp.VB_UserMemId = -607
Public Event MouseEnter()
Attribute MouseEnter.VB_Description = "Occurs when the user moves the mouse into the control."
Public Event MouseLeave()
Attribute MouseLeave.VB_Description = "Occurs when the user moves the mouse out of the control."
Public Event OLECompleteDrag(Effect As Long)
Attribute OLECompleteDrag.VB_Description = "Occurs at the OLE drag/drop source control after a manual or automatic drag/drop has been completed or canceled."
Public Event OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
Attribute OLEDragDrop.VB_Description = "Occurs when data is dropped onto the control via an OLE drag/drop operation, and OLEDropMode is set to manual."
Public Event OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
Attribute OLEDragOver.VB_Description = "Occurs when the mouse is moved over the control during an OLE drag/drop operation, if its OLEDropMode property is set to manual."
Public Event OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
Attribute OLEGiveFeedback.VB_Description = "Occurs at the source control of an OLE drag/drop operation when the mouse cursor needs to be changed."
Public Event OLESetData(Data As DataObject, DataFormat As Integer)
Attribute OLESetData.VB_Description = "Occurs at the OLE drag/drop source control when the drop target requests data that was not provided to the DataObject during the OLEDragStart event."
Public Event OLEStartDrag(Data As DataObject, AllowedEffects As Long)
Attribute OLEStartDrag.VB_Description = "Occurs when an OLE drag/drop operation is initiated either manually or automatically."

Private Type PAINTSTRUCT
    hDC As Long
    fErase As Long
    rcPaint As RECT
    fRestore As Long
    fIncUpdate As Long
    rgbReserved(0 To 31) As Byte
End Type

Private Declare Function BeginPaint Lib "user32" (ByVal hWnd As Long, ByRef lpPaint As PAINTSTRUCT) As Long
Private Declare Function EndPaint Lib "user32" (ByVal hWnd As Long, ByRef lpPaint As PAINTSTRUCT) As Long
Private Declare Function InvalidateRect Lib "user32" (ByVal hWnd As Long, ByVal lpRect As Long, ByVal bErase As Long) As Long
Private Declare Function UpdateWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function MapWindowPoints Lib "user32" (ByVal hWndFrom As Long, ByVal hWndTo As Long, ByRef lppt As Any, ByVal cPoints As Long) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, ByRef lpPoint As POINTAPI) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function FrameRect Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal XSrc As Long, ByVal YSrc As Long, ByVal dwRop As Long) As Long
Private Declare Function SetViewportOrgEx Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByRef lpPoint As POINTAPI) As Long
Private Declare Function DrawThemeParentBackground Lib "uxtheme" (ByVal hWnd As Long, ByVal hDC As Long, ByRef pRect As RECT) As Long
Private Declare Function LoadCursor Lib "user32" Alias "LoadCursorW" (ByVal hInstance As Long, ByVal lpCursorName As Any) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

Private Const HWND_DESKTOP As Long = 0&
Private Const SRCCOPY As Long = &HCC0020
Private Const PRF_CLIENT As Long = &H4&
Private Const WM_MOVE As Long = &H3
Private Const WM_PAINT As Long = &HF
Private Const WM_ERASEBKGND As Long = &H14
Private Const WM_SETCURSOR As Long = &H20, HTCLIENT As Long = 1
Private Const WM_CONTEXTMENU As Long = &H7B
Private Const WM_MOUSELEAVE As Long = &H2A3
Private Const WM_PRINTCLIENT As Long = &H318
Private Const WM_THEMECHANGED As Long = &H31A

Implements IWinSubclass
Implements OLEGuids.IObjectSafety
Implements OLEGuids.IPerPropertyBrowsingVB

Private GDIPictureBoxDesignMode As Boolean
Private GDIPictureBoxAttached As Boolean
Private GDIPictureBoxInPaint As Boolean
Private GDIPictureBoxMouseOver As Boolean
Private DispIDMousePointer As Long
Private m_LastStatus As Long

Private PropPicture As GDIPicture
Private PropBackColor As OLE_COLOR
Private PropTransparent As Boolean
Private PropBorderStyle As CCBorderStyleConstants
Private PropScaleMode As GdpScaleModeConstants
Private PropInterpolation As GdpInterpolationConstants
Private PropOpacity As Byte
Private PropRotationDegrees As Single
Private PropAutoSize As Boolean
Private PropDPIScale As Boolean
Private PropVisualStyles As Boolean
Private PropMousePointer As Integer
Private PropMouseIcon As IPictureDisp
Private PropMouseTrack As Boolean

Private Sub IObjectSafety_GetInterfaceSafetyOptions(ByRef riid As OLEGuids.OLECLSID, ByRef pdwSupportedOptions As Long, ByRef pdwEnabledOptions As Long)
Const INTERFACESAFE_FOR_UNTRUSTED_CALLER As Long = &H1, INTERFACESAFE_FOR_UNTRUSTED_DATA As Long = &H2
pdwSupportedOptions = INTERFACESAFE_FOR_UNTRUSTED_CALLER Or INTERFACESAFE_FOR_UNTRUSTED_DATA
pdwEnabledOptions = INTERFACESAFE_FOR_UNTRUSTED_CALLER Or INTERFACESAFE_FOR_UNTRUSTED_DATA
End Sub

Private Sub IObjectSafety_SetInterfaceSafetyOptions(ByRef riid As OLEGuids.OLECLSID, ByVal dwOptionsSetMask As Long, ByVal dwEnabledOptions As Long)
End Sub

Private Sub IPerPropertyBrowsingVB_GetDisplayString(ByRef Handled As Boolean, ByVal DispID As Long, ByRef DisplayName As String)
If DispID = DispIDMousePointer Then
    Call ComCtlsIPPBSetDisplayStringMousePointer(PropMousePointer, DisplayName)
    Handled = True
End If
End Sub

Private Sub IPerPropertyBrowsingVB_GetPredefinedStrings(ByRef Handled As Boolean, ByVal DispID As Long, ByRef StringsOut() As String, ByRef CookiesOut() As Long)
If DispID = DispIDMousePointer Then
    Call ComCtlsIPPBSetPredefinedStringsMousePointer(StringsOut(), CookiesOut())
    Handled = True
End If
End Sub

Private Sub IPerPropertyBrowsingVB_GetPredefinedValue(ByRef Handled As Boolean, ByVal DispID As Long, ByVal Cookie As Long, ByRef Value As Variant)
If DispID = DispIDMousePointer Then
    Value = Cookie
    Handled = True
End If
End Sub

Private Sub UserControl_Initialize()
Call SetVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
End Sub

Private Sub UserControl_InitProperties()
If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
On Error Resume Next
GDIPictureBoxDesignMode = Not Ambient.UserMode
On Error GoTo 0
Set PropPicture = Nothing
PropBackColor = vbButtonFace
UserControl.BackColor = PropBackColor
PropTransparent = False
PropBorderStyle = CCBorderStyleNone
PropScaleMode = GdpScaleModeFit
PropInterpolation = GdpInterpolationHighQualityBicubic
PropOpacity = 255
PropRotationDegrees = 0!
PropAutoSize = False
PropDPIScale = False
PropVisualStyles = True
PropMousePointer = 0
Set PropMouseIcon = Nothing
PropMouseTrack = False
Call InitControlWindow
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
On Error Resume Next
GDIPictureBoxDesignMode = Not Ambient.UserMode
On Error GoTo 0
With PropBag
    PropBackColor = .ReadProperty("BackColor", vbButtonFace)
    UserControl.BackColor = PropBackColor
    PropTransparent = .ReadProperty("Transparent", False)
    PropBorderStyle = .ReadProperty("BorderStyle", CCBorderStyleNone)
    If PropBorderStyle < CCBorderStyleNone Or PropBorderStyle > CCBorderStyleRaised Then PropBorderStyle = CCBorderStyleNone
    PropScaleMode = .ReadProperty("ScaleMode", GdpScaleModeFit)
    If PropScaleMode < GdpScaleModeActualSize Or PropScaleMode > GdpScaleModeTile Then PropScaleMode = GdpScaleModeFit
    PropInterpolation = .ReadProperty("Interpolation", GdpInterpolationHighQualityBicubic)
    If PropInterpolation < GdpInterpolationDefault Or PropInterpolation > GdpInterpolationHighQualityBicubic Then PropInterpolation = GdpInterpolationHighQualityBicubic
    Dim OpTmp As Long
    OpTmp = CLng(.ReadProperty("Opacity", 255))
    If OpTmp < 0 Then OpTmp = 0 Else If OpTmp > 255 Then OpTmp = 255
    PropOpacity = CByte(OpTmp)
    PropRotationDegrees = .ReadProperty("RotationDegrees", 0!)
    PropAutoSize = .ReadProperty("AutoSize", False)
    PropDPIScale = .ReadProperty("DPIScale", False)
    PropVisualStyles = .ReadProperty("VisualStyles", True)
    UserControl.Enabled = .ReadProperty("Enabled", True)
    Dim DropVal As Long
    DropVal = .ReadProperty("OLEDropMode", vbOLEDropNone)
    If DropVal = OLEDropModeNone Or DropVal = OLEDropModeManual Then
        UserControl.OLEDropMode = DropVal
    Else
        UserControl.OLEDropMode = vbOLEDropNone
    End If
    PropMousePointer = .ReadProperty("MousePointer", 0)
    Select Case PropMousePointer
        Case 0 To 16, 99
        Case Else
            PropMousePointer = 0
    End Select
    Set PropMouseIcon = .ReadProperty("MouseIcon", Nothing)
    PropMouseTrack = .ReadProperty("MouseTrack", False)
End With
Call InitControlWindow
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
With PropBag
    .WriteProperty "BackColor", PropBackColor, vbButtonFace
    .WriteProperty "Transparent", PropTransparent, False
    .WriteProperty "BorderStyle", PropBorderStyle, CCBorderStyleNone
    .WriteProperty "ScaleMode", PropScaleMode, GdpScaleModeFit
    .WriteProperty "Interpolation", PropInterpolation, GdpInterpolationHighQualityBicubic
    .WriteProperty "Opacity", PropOpacity, 255
    .WriteProperty "RotationDegrees", PropRotationDegrees, 0!
    .WriteProperty "AutoSize", PropAutoSize, False
    .WriteProperty "DPIScale", PropDPIScale, False
    .WriteProperty "VisualStyles", PropVisualStyles, True
    .WriteProperty "Enabled", UserControl.Enabled, True
    .WriteProperty "OLEDropMode", UserControl.OLEDropMode, vbOLEDropNone
    .WriteProperty "MousePointer", PropMousePointer, 0
    .WriteProperty "MouseIcon", PropMouseIcon, Nothing
    .WriteProperty "MouseTrack", PropMouseTrack, False
End With
End Sub

Private Sub UserControl_AmbientChanged(PropertyName As String)
If GDIPictureBoxDesignMode = True And PropTransparent = True Then
    If PropertyName = "BackColor" Or PropertyName = vbNullString Then UserControl.Refresh
End If
End Sub

Private Sub UserControl_Show()
If GDIPictureBoxDesignMode = True And PropTransparent = True Then UserControl.Refresh
End Sub

Private Sub UserControl_Paint()
If GDIPictureBoxDesignMode = True Then
    Call PaintSurface(UserControl.hDC)
End If
End Sub

Private Sub UserControl_Click()
RaiseEvent Click
End Sub

Private Sub UserControl_DblClick()
RaiseEvent DblClick
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
RaiseEvent MouseDown(Button, Shift, UserControl.ScaleX(X, vbPixels, vbTwips), UserControl.ScaleY(Y, vbPixels, vbTwips))
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
If GDIPictureBoxMouseOver = False And PropMouseTrack = True Then
    GDIPictureBoxMouseOver = True
    Call SubclassRequestMouseLeave(UserControl.hWnd)
    RaiseEvent MouseEnter
    If UserControl.hWnd = 0 Then Exit Sub
End If
RaiseEvent MouseMove(Button, Shift, UserControl.ScaleX(X, vbPixels, vbTwips), UserControl.ScaleY(Y, vbPixels, vbTwips))
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
RaiseEvent MouseUp(Button, Shift, UserControl.ScaleX(X, vbPixels, vbTwips), UserControl.ScaleY(Y, vbPixels, vbTwips))
End Sub

Private Sub UserControl_OLECompleteDrag(Effect As Long)
RaiseEvent OLECompleteDrag(Effect)
End Sub

Private Sub UserControl_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
RaiseEvent OLEDragDrop(Data, Effect, Button, Shift, UserControl.ScaleX(X, vbPixels, vbContainerPosition), UserControl.ScaleY(Y, vbPixels, vbContainerPosition))
End Sub

Private Sub UserControl_OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
RaiseEvent OLEDragOver(Data, Effect, Button, Shift, UserControl.ScaleX(X, vbPixels, vbContainerPosition), UserControl.ScaleY(Y, vbPixels, vbContainerPosition), State)
End Sub

Private Sub UserControl_OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
RaiseEvent OLEGiveFeedback(Effect, DefaultCursors)
End Sub

Private Sub UserControl_OLESetData(Data As DataObject, DataFormat As Integer)
RaiseEvent OLESetData(Data, DataFormat)
End Sub

Private Sub UserControl_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
RaiseEvent OLEStartDrag(Data, AllowedEffects)
End Sub

Public Sub OLEDrag()
Attribute OLEDrag.VB_Description = "Starts an OLE drag/drop event with the given control as the source."
UserControl.OLEDrag
End Sub

Private Sub UserControl_Resize()
Static InProc As Boolean
If InProc = True Then Exit Sub
InProc = True
If DPICorrectionFactor() <> 1 Then Call SyncObjectRectsToContainer(Me)
Call InvalidateView
InProc = False
End Sub

Private Sub UserControl_Terminate()
Call RemoveVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
Call DestroyGDIPictureBox
End Sub

Public Property Get Name() As String
Attribute Name.VB_Description = "Returns the name used in code to identify an object."
Name = Ambient.DisplayName
End Property

Public Property Get Tag() As String
Attribute Tag.VB_Description = "Stores any extra data needed for your program."
Tag = Extender.Tag
End Property

Public Property Let Tag(ByVal Value As String)
Extender.Tag = Value
End Property

Public Property Get Parent() As Object
Attribute Parent.VB_Description = "Returns the object on which this object is located."
Set Parent = UserControl.Parent
End Property

Public Property Get Container() As Object
Attribute Container.VB_Description = "Returns the container of an object."
Set Container = Extender.Container
End Property

Public Property Set Container(ByVal Value As Object)
Set Extender.Container = Value
End Property

Public Property Get Left() As Single
Attribute Left.VB_Description = "Returns/sets the distance between the internal left edge of an object and the left edge of its container."
Left = Extender.Left
End Property

Public Property Let Left(ByVal Value As Single)
Extender.Left = Value
End Property

Public Property Get Top() As Single
Attribute Top.VB_Description = "Returns/sets the distance between the internal top edge of an object and the top edge of its container."
Top = Extender.Top
End Property

Public Property Let Top(ByVal Value As Single)
Extender.Top = Value
End Property

Public Property Get Width() As Single
Attribute Width.VB_Description = "Returns/sets the width of an object."
Width = Extender.Width
End Property

Public Property Let Width(ByVal Value As Single)
Extender.Width = Value
End Property

Public Property Get Height() As Single
Attribute Height.VB_Description = "Returns/sets the height of an object."
Height = Extender.Height
End Property

Public Property Let Height(ByVal Value As Single)
Extender.Height = Value
End Property

Public Property Get Visible() As Boolean
Attribute Visible.VB_Description = "Returns/sets a value that determines whether an object is visible or hidden."
Visible = Extender.Visible
End Property

Public Property Let Visible(ByVal Value As Boolean)
Extender.Visible = Value
End Property

Public Property Get Align() As Integer
Attribute Align.VB_Description = "Returns/sets a value that determines where an object is displayed on a form."
Align = Extender.Align
End Property

Public Property Let Align(ByVal Value As Integer)
Extender.Align = Value
End Property

Public Property Get ToolTipText() As String
Attribute ToolTipText.VB_Description = "Returns/sets the text displayed when the mouse is paused over the control."
Attribute ToolTipText.VB_MemberFlags = "400"
ToolTipText = Extender.ToolTipText
End Property

Public Property Let ToolTipText(ByVal Value As String)
Extender.ToolTipText = Value
End Property

Public Property Get HelpContextID() As Long
Attribute HelpContextID.VB_Description = "Specifies the default Help file context ID for an object."
HelpContextID = Extender.HelpContextID
End Property

Public Property Let HelpContextID(ByVal Value As Long)
Extender.HelpContextID = Value
End Property

Public Property Get WhatsThisHelpID() As Long
Attribute WhatsThisHelpID.VB_Description = "Returns/sets an associated context number for an object."
Attribute WhatsThisHelpID.VB_MemberFlags = "400"
WhatsThisHelpID = Extender.WhatsThisHelpID
End Property

Public Property Let WhatsThisHelpID(ByVal Value As Long)
Extender.WhatsThisHelpID = Value
End Property

Public Property Get DragIcon() As IPictureDisp
Attribute DragIcon.VB_Description = "Returns/sets the icon to be displayed as the pointer in a drag-and-drop operation."
Attribute DragIcon.VB_MemberFlags = "400"
Set DragIcon = Extender.DragIcon
End Property

Public Property Let DragIcon(ByVal Value As IPictureDisp)
Extender.DragIcon = Value
End Property

Public Property Set DragIcon(ByVal Value As IPictureDisp)
Set Extender.DragIcon = Value
End Property

Public Property Get DragMode() As Integer
Attribute DragMode.VB_Description = "Returns/sets a value that determines whether manual or automatic drag mode is used."
Attribute DragMode.VB_MemberFlags = "400"
DragMode = Extender.DragMode
End Property

Public Property Let DragMode(ByVal Value As Integer)
Extender.DragMode = Value
End Property

Public Sub Drag(Optional ByRef Action As Variant)
Attribute Drag.VB_Description = "Begins, ends, or cancels a drag operation of any object except Line, Menu, Shape, or Timer."
If IsMissing(Action) Then Extender.Drag Else Extender.Drag Action
End Sub

Public Sub Move(ByVal Left As Single, Optional ByRef Top As Variant, Optional ByRef Width As Variant, Optional ByRef Height As Variant)
Attribute Move.VB_Description = "Moves an object."
If IsMissing(Top) Then
    Extender.Move Left
ElseIf IsMissing(Width) Then
    Extender.Move Left, Top
ElseIf IsMissing(Height) Then
    Extender.Move Left, Top, Width
Else
    Extender.Move Left, Top, Width, Height
End If
End Sub

Public Sub ZOrder(Optional ByRef Position As Variant)
Attribute ZOrder.VB_Description = "Places a specified object at the front or back of the z-order within its graphical level."
If IsMissing(Position) Then Extender.ZOrder Else Extender.ZOrder Position
End Sub

Public Property Get Object() As Object
Attribute Object.VB_Description = "Returns an object in a control."
Set Object = Me
End Property

Public Property Get hWnd() As Long
Attribute hWnd.VB_Description = "Returns a handle to a control."
Attribute hWnd.VB_UserMemId = -515
hWnd = UserControl.hWnd
End Property

Public Property Get hWndUserControl() As Long
Attribute hWndUserControl.VB_Description = "Returns a handle to a UserControl."
hWndUserControl = UserControl.hWnd
End Property

Public Property Get Picture() As GDIPicture
Attribute Picture.VB_Description = "Returns/sets a GDIPicture object displayed by the control."
Set Picture = PropPicture
End Property

Public Property Set Picture(ByVal Value As GDIPicture)
If PropPicture Is Value Then
    If Not Value Is Nothing Then
        If PropAutoSize = True Then Call ApplyAutoSize
    End If
    Call InvalidateView
    Exit Property
End If
Set PropPicture = Value
If Value Is Nothing Then
    m_LastStatus = 0
Else
    m_LastStatus = Value.LastStatus
End If
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
If UserControl.hWnd <> 0 Then RaiseEvent PictureChanged
End Property

Public Property Get LastStatus() As Long
Attribute LastStatus.VB_Description = "Returns the last GDI+ status code recorded by the control or its Picture."
If m_LastStatus = 0 And Not PropPicture Is Nothing Then
    LastStatus = PropPicture.LastStatus
Else
    LastStatus = m_LastStatus
End If
End Property

Public Property Get HasImage() As Boolean
Attribute HasImage.VB_Description = "Returns True if a valid GDIPicture is assigned and holds an image."
If Not PropPicture Is Nothing Then
    HasImage = PropPicture.HasImage
End If
End Property

Public Property Get ImageWidth() As Long
Attribute ImageWidth.VB_Description = "Returns the source image width in pixels, or 0 if no image is loaded."
If Not PropPicture Is Nothing Then
    ImageWidth = PropPicture.Width
End If
End Property

Public Property Get ImageHeight() As Long
Attribute ImageHeight.VB_Description = "Returns the source image height in pixels, or 0 if no image is loaded."
If Not PropPicture Is Nothing Then
    ImageHeight = PropPicture.Height
End If
End Property

Public Property Get ClientWidth() As Long
Attribute ClientWidth.VB_Description = "Returns the interior client width in pixels."
If UserControl.hWnd <> 0 Then
    Dim RC As RECT
    GetClientRect UserControl.hWnd, RC
    ClientWidth = RC.Right - RC.Left
    If ClientWidth < 0 Then ClientWidth = 0
End If
End Property

Public Property Get ClientHeight() As Long
Attribute ClientHeight.VB_Description = "Returns the interior client height in pixels."
If UserControl.hWnd <> 0 Then
    Dim RC As RECT
    GetClientRect UserControl.hWnd, RC
    ClientHeight = RC.Bottom - RC.Top
    If ClientHeight < 0 Then ClientHeight = 0
End If
End Property

Public Property Get BackColor() As OLE_COLOR
Attribute BackColor.VB_Description = "Returns/sets the background color used when Transparent is False."
Attribute BackColor.VB_UserMemId = -501
BackColor = PropBackColor
End Property

Public Property Let BackColor(ByVal Value As OLE_COLOR)
PropBackColor = Value
UserControl.BackColor = Value
Call InvalidateView
UserControl.PropertyChanged "BackColor"
End Property

Public Property Get Transparent() As Boolean
Attribute Transparent.VB_Description = "Returns/sets whether the control composites alpha channels over its parent background."
Transparent = PropTransparent
End Property

Public Property Let Transparent(ByVal Value As Boolean)
PropTransparent = Value
Call InvalidateView
UserControl.PropertyChanged "Transparent"
End Property

Public Property Get BorderStyle() As CCBorderStyleConstants
Attribute BorderStyle.VB_Description = "Returns/sets the border style."
Attribute BorderStyle.VB_UserMemId = -504
BorderStyle = PropBorderStyle
End Property

Public Property Let BorderStyle(ByVal Value As CCBorderStyleConstants)
Select Case Value
    Case CCBorderStyleNone, CCBorderStyleSingle, CCBorderStyleThin, CCBorderStyleSunken, CCBorderStyleRaised
        PropBorderStyle = Value
    Case Else
        Err.Raise 380
End Select
If UserControl.hWnd <> 0 Then Call ComCtlsChangeBorderStyle(UserControl.hWnd, PropBorderStyle)
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
UserControl.PropertyChanged "BorderStyle"
End Property

Public Property Get ScaleMode() As GdpScaleModeConstants
Attribute ScaleMode.VB_Description = "Returns/sets how the image is sized inside the control client area."
ScaleMode = PropScaleMode
End Property

Public Property Let ScaleMode(ByVal Value As GdpScaleModeConstants)
Select Case Value
    Case GdpScaleModeActualSize, GdpScaleModeFit, GdpScaleModeFill, GdpScaleModeStretch, GdpScaleModeCenter, GdpScaleModeTile
        PropScaleMode = Value
    Case Else
        Err.Raise 380
End Select
Call InvalidateView
UserControl.PropertyChanged "ScaleMode"
End Property

Public Property Get Interpolation() As GdpInterpolationConstants
Attribute Interpolation.VB_Description = "Returns/sets the GDI+ interpolation quality used when rendering."
Interpolation = PropInterpolation
End Property

Public Property Let Interpolation(ByVal Value As GdpInterpolationConstants)
If Value < GdpInterpolationDefault Or Value > GdpInterpolationHighQualityBicubic Then Err.Raise 380
PropInterpolation = Value
Call InvalidateView
UserControl.PropertyChanged "Interpolation"
End Property

Public Property Get Opacity() As Byte
Attribute Opacity.VB_Description = "Returns/sets the master rendering opacity (0 to 255)."
Opacity = PropOpacity
End Property

Public Property Let Opacity(ByVal Value As Byte)
PropOpacity = Value
Call InvalidateView
UserControl.PropertyChanged "Opacity"
End Property

Public Property Get RotationDegrees() As Single
Attribute RotationDegrees.VB_Description = "Returns/sets clockwise rotation angle in degrees when rendering."
RotationDegrees = PropRotationDegrees
End Property

Public Property Let RotationDegrees(ByVal Value As Single)
PropRotationDegrees = Value
Call InvalidateView
UserControl.PropertyChanged "RotationDegrees"
End Property

Public Property Get AutoSize() As Boolean
Attribute AutoSize.VB_Description = "Returns/sets whether the control automatically resizes to match the loaded image."
AutoSize = PropAutoSize
End Property

Public Property Let AutoSize(ByVal Value As Boolean)
PropAutoSize = Value
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
UserControl.PropertyChanged "AutoSize"
End Property

Public Property Get DPIScale() As Boolean
Attribute DPIScale.VB_Description = "Returns/sets whether AutoSize and ActualSize/Center modes scale pixels by system DPI."
DPIScale = PropDPIScale
End Property

Public Property Let DPIScale(ByVal Value As Boolean)
PropDPIScale = Value
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
UserControl.PropertyChanged "DPIScale"
End Property

Public Property Get VisualStyles() As Boolean
Attribute VisualStyles.VB_Description = "Returns/sets whether visual styles are used."
VisualStyles = PropVisualStyles
End Property

Public Property Let VisualStyles(ByVal Value As Boolean)
PropVisualStyles = Value
If UserControl.hWnd <> 0 Then
    If EnabledVisualStyles() = True And PropVisualStyles = True Then
        Call ActivateVisualStyles(UserControl.hWnd)
    Else
        Call RemoveVisualStyles(UserControl.hWnd)
    End If
End If
Call InvalidateView
UserControl.PropertyChanged "VisualStyles"
End Property

Public Property Get Enabled() As Boolean
Attribute Enabled.VB_Description = "Returns/sets a value that determines whether an object can respond to user-generated events."
Attribute Enabled.VB_UserMemId = -514
Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
UserControl.Enabled = Value
Call InvalidateView
UserControl.PropertyChanged "Enabled"
End Property

Public Property Get OLEDropMode() As OLEDropModeConstants
Attribute OLEDropMode.VB_Description = "Returns/Sets whether this object can act as an OLE drop target."
OLEDropMode = UserControl.OLEDropMode
End Property

Public Property Let OLEDropMode(ByVal Value As OLEDropModeConstants)
Select Case Value
    Case OLEDropModeNone, OLEDropModeManual
        UserControl.OLEDropMode = Value
    Case Else
        Err.Raise 380
End Select
UserControl.PropertyChanged "OLEDropMode"
End Property

Public Property Get MousePointer() As Integer
Attribute MousePointer.VB_Description = "Returns/sets the type of mouse pointer displayed when over part of an object."
MousePointer = PropMousePointer
End Property

Public Property Let MousePointer(ByVal Value As Integer)
Select Case Value
    Case 0 To 16, 99
        PropMousePointer = Value
    Case Else
        Err.Raise 380
End Select
UserControl.PropertyChanged "MousePointer"
End Property

Public Property Get MouseIcon() As IPictureDisp
Attribute MouseIcon.VB_Description = "Sets a custom mouse icon."
Set MouseIcon = PropMouseIcon
End Property

Public Property Let MouseIcon(ByVal Value As IPictureDisp)
Set Me.MouseIcon = Value
End Property

Public Property Set MouseIcon(ByVal Value As IPictureDisp)
If Value Is Nothing Then
    Set PropMouseIcon = Nothing
Else
    Set PropMouseIcon = Value
End If
UserControl.PropertyChanged "MouseIcon"
End Property

Public Property Get MouseTrack() As Boolean
Attribute MouseTrack.VB_Description = "Returns/sets whether mouse events occurs when the mouse pointer enters or leaves the control."
MouseTrack = PropMouseTrack
End Property

Public Property Let MouseTrack(ByVal Value As Boolean)
PropMouseTrack = Value
UserControl.PropertyChanged "MouseTrack"
End Property

Public Function LoadFile(ByVal FilePath As String) As Boolean
Attribute LoadFile.VB_Description = "Loads an image file into a new GDIPicture and assigns it to Picture."
Dim NewPic As GDIPicture
Set NewPic = New GDIPicture
If NewPic.LoadFile(FilePath) = True Then
    Set Me.Picture = NewPic
    LoadFile = True
Else
    m_LastStatus = NewPic.LastStatus
End If
End Function

Public Function LoadBytes(ByRef Data() As Byte) As Boolean
Attribute LoadBytes.VB_Description = "Loads an encoded image byte array into a new GDIPicture and assigns it to Picture."
Dim NewPic As GDIPicture
Set NewPic = New GDIPicture
If NewPic.LoadBytes(Data()) = True Then
    Set Me.Picture = NewPic
    LoadBytes = True
Else
    m_LastStatus = NewPic.LastStatus
End If
End Function

Public Function LoadStream(ByVal StreamObj As IUnknown) As Boolean
Attribute LoadStream.VB_Description = "Loads an image from a COM IStream into a new GDIPicture and assigns it to Picture."
Dim NewPic As GDIPicture
Set NewPic = New GDIPicture
If NewPic.LoadStream(StreamObj) = True Then
    Set Me.Picture = NewPic
    LoadStream = True
Else
    m_LastStatus = NewPic.LastStatus
End If
End Function

Public Function LoadRes(ByVal ResID As Variant, Optional ByVal ResType As Variant = "CUSTOM") As Boolean
Attribute LoadRes.VB_Description = "Loads an image resource into a new GDIPicture and assigns it to Picture."
Dim NewPic As GDIPicture
Set NewPic = New GDIPicture
If NewPic.LoadRes(ResID, ResType) = True Then
    Set Me.Picture = NewPic
    LoadRes = True
Else
    m_LastStatus = NewPic.LastStatus
End If
End Function

Public Function LoadPicture(ByVal Pic As IPictureDisp) As Boolean
Attribute LoadPicture.VB_Description = "Converts a VB6 IPictureDisp/StdPicture into a GDIPicture and assigns it to Picture."
Dim NewPic As GDIPicture
Set NewPic = New GDIPicture
If NewPic.FromPicture(Pic) = True Then
    Set Me.Picture = NewPic
    LoadPicture = True
Else
    m_LastStatus = NewPic.LastStatus
End If
End Function

Public Sub Clear()
Attribute Clear.VB_Description = "Clears the current image and triggers a repaint."
m_LastStatus = 0
If PropPicture Is Nothing Then Exit Sub
Set PropPicture = Nothing
Call InvalidateView
If UserControl.hWnd <> 0 Then RaiseEvent PictureChanged
End Sub

Public Sub Refresh()
Attribute Refresh.VB_Description = "Forces a complete repaint of an object."
Attribute Refresh.VB_UserMemId = -550
If UserControl.hWnd <> 0 Then
    InvalidateRect UserControl.hWnd, 0&, 0&
    UpdateWindow UserControl.hWnd
Else
    UserControl.Refresh
End If
End Sub

Private Sub InitControlWindow()
If UserControl.hWnd <> 0 Then
    Call ComCtlsChangeBorderStyle(UserControl.hWnd, PropBorderStyle)
    If EnabledVisualStyles() = True And PropVisualStyles = True Then
        Call ActivateVisualStyles(UserControl.hWnd)
    Else
        Call RemoveVisualStyles(UserControl.hWnd)
    End If
End If
If GDIPictureBoxDesignMode = False And UserControl.hWnd <> 0 And GDIPictureBoxAttached = False Then
    GDIPictureBoxAttached = SubclassAttach(UserControl.hWnd, Me, 0&)
End If
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Sub

Private Sub DestroyGDIPictureBox()
If UserControl.hWnd <> 0 Then
    Call SubclassDetach(UserControl.hWnd, Me)
End If
GDIPictureBoxAttached = False
GDIPictureBoxInPaint = False
GDIPictureBoxMouseOver = False
Set PropPicture = Nothing
End Sub

Private Sub InvalidateView()
If UserControl.hWnd <> 0 Then
    InvalidateRect UserControl.hWnd, 0&, 0&
    If GDIPictureBoxDesignMode = True Then UserControl.Refresh
End If
End Sub

Private Sub ApplyAutoSize()
If PropAutoSize = False Then Exit Sub
If PropPicture Is Nothing Then Exit Sub
If PropPicture.HasImage = False Then Exit Sub
Static InProc As Boolean
If InProc = True Then Exit Sub
InProc = True
Dim TargetW As Long, TargetH As Long
TargetW = PropPicture.Width
TargetH = PropPicture.Height
If TargetW > 0 And TargetH > 0 Then
    If PropDPIScale = True Then
        TargetW = CLng(CDbl(TargetW) * CDbl(PixelsPerDIP_X()))
        TargetH = CLng(CDbl(TargetH) * CDbl(PixelsPerDIP_Y()))
        If TargetW < 1 Then TargetW = 1
        If TargetH < 1 Then TargetH = 1
    End If
    If TargetW > 16000 Then TargetW = 16000
    If TargetH > 16000 Then TargetH = 16000
    Dim WndRect As RECT, ClRect As RECT
    Dim NCW As Long, NCH As Long
    If UserControl.hWnd <> 0 Then
        GetWindowRect UserControl.hWnd, WndRect
        GetClientRect UserControl.hWnd, ClRect
        NCW = (WndRect.Right - WndRect.Left) - (ClRect.Right - ClRect.Left)
        NCH = (WndRect.Bottom - WndRect.Top) - (ClRect.Bottom - ClRect.Top)
        If NCW < 0 Then NCW = 0
        If NCH < 0 Then NCH = 0
    End If
    On Error Resume Next
    With UserControl
        .Size .ScaleX(TargetW + NCW, vbPixels, vbTwips), .ScaleY(TargetH + NCH, vbPixels, vbTwips)
    End With
    On Error GoTo 0
End If
InProc = False
End Sub

Private Sub PaintSurface(ByVal TargetDC As Long)
If TargetDC = 0 Or UserControl.hWnd = 0 Then Exit Sub
If GDIPictureBoxInPaint = True Then Exit Sub
GDIPictureBoxInPaint = True

Dim RC As RECT
GetClientRect UserControl.hWnd, RC
Dim ClientW As Long, ClientH As Long
ClientW = RC.Right - RC.Left
ClientH = RC.Bottom - RC.Top
If ClientW <= 0 Or ClientH <= 0 Then
    GDIPictureBoxInPaint = False
    Exit Sub
End If

Dim hMemDC As Long, hBmp As Long, hBmpOld As Long
hMemDC = CreateCompatibleDC(TargetDC)
If hMemDC = 0 Then
    GDIPictureBoxInPaint = False
    Exit Sub
End If
hBmp = CreateCompatibleBitmap(TargetDC, ClientW, ClientH)
If hBmp = 0 Then
    DeleteDC hMemDC
    GDIPictureBoxInPaint = False
    Exit Sub
End If
hBmpOld = SelectObject(hMemDC, hBmp)

Dim hBrush As Long
hBrush = CreateSolidBrush(WinColor(PropBackColor))
If hBrush <> 0 Then
    FillRect hMemDC, RC, hBrush
    DeleteObject hBrush
End If

If PropTransparent = True Then
    If GDIPictureBoxDesignMode = False Then
        If UserControl.ContainerHwnd <> 0 Then
            Dim UseThemeBg As Boolean
            UseThemeBg = CBool(EnabledVisualStyles() = True And PropVisualStyles = True)
            If UseThemeBg = True Then
                DrawThemeParentBackground UserControl.hWnd, hMemDC, RC
            End If
            Dim Pt As POINTAPI, OldOrg As POINTAPI
            Pt.X = 0: Pt.Y = 0
            MapWindowPoints UserControl.hWnd, UserControl.ContainerHwnd, Pt, 1
            SetViewportOrgEx hMemDC, -Pt.X, -Pt.Y, OldOrg
            If UseThemeBg = False Then
                SendMessage UserControl.ContainerHwnd, WM_PRINTCLIENT, hMemDC, ByVal PRF_CLIENT
            End If
            SendMessage UserControl.ContainerHwnd, WM_PAINT, hMemDC, ByVal 0&
            SetViewportOrgEx hMemDC, OldOrg.X, OldOrg.Y, OldOrg
        End If
    Else
        hBrush = CreateSolidBrush(WinColor(ComCtlsDesignContainerBackColor(UserControl.Extender, Ambient.BackColor)))
        If hBrush <> 0 Then
            FillRect hMemDC, RC, hBrush
            DeleteObject hBrush
        End If
    End If
End If

If Not PropPicture Is Nothing Then
    If PropPicture.HasImage = True Then
        Dim EffOpacity As Byte
        If UserControl.Enabled = True Then
            EffOpacity = PropOpacity
        ElseIf PropOpacity > 0 Then
            Dim DisOp As Long
            DisOp = CLng(PropOpacity) \ 2
            If DisOp < 1 Then DisOp = 1
            EffOpacity = CByte(DisOp)
        Else
            EffOpacity = 0
        End If
        Dim DpiSX As Single, DpiSY As Single
        If PropDPIScale = True Then
            DpiSX = PixelsPerDIP_X()
            DpiSY = PixelsPerDIP_Y()
        Else
            DpiSX = 1!
            DpiSY = 1!
        End If
        Call PropPicture.FDrawToDC(hMemDC, 0&, 0&, ClientW, ClientH, PropScaleMode, PropInterpolation, EffOpacity, 0&, 0&, -1&, -1&, PropRotationDegrees, DpiSX, DpiSY)
    End If
ElseIf GDIPictureBoxDesignMode = True And PropBorderStyle = CCBorderStyleNone Then
    Dim hFrameBrush As Long
    hFrameBrush = CreateSolidBrush(WinColor(vbButtonShadow))
    If hFrameBrush <> 0 Then
        FrameRect hMemDC, RC, hFrameBrush
        DeleteObject hFrameBrush
    End If
End If

BitBlt TargetDC, 0&, 0&, ClientW, ClientH, hMemDC, 0&, 0&, SRCCOPY
SelectObject hMemDC, hBmpOld
DeleteObject hBmp
DeleteDC hMemDC

GDIPictureBoxInPaint = False
End Sub

Private Function IWinSubclass_WndProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal dwRefData As Long, ByRef Handled As Boolean) As Long
Select Case wMsg
    Case WM_ERASEBKGND
        Handled = True
        IWinSubclass_WndProc = 1
        Exit Function
    Case WM_PAINT
        If wParam = 0 Then
            Dim PS As PAINTSTRUCT, hDC As Long
            hDC = BeginPaint(hWnd, PS)
            If hDC <> 0 Then Call PaintSurface(hDC)
            EndPaint hWnd, PS
        Else
            Call PaintSurface(wParam)
        End If
        Handled = True
        IWinSubclass_WndProc = 0
        Exit Function
    Case WM_PRINTCLIENT
        If wParam <> 0 Then Call PaintSurface(wParam)
        Handled = True
        IWinSubclass_WndProc = 0
        Exit Function
    Case WM_MOVE, WM_THEMECHANGED
        If PropTransparent = True Then Call InvalidateView
    Case WM_SETCURSOR
        If wParam = UserControl.hWnd And LoWord(lParam) = HTCLIENT Then
            If PropMousePointer <> 0 Then
                If PropMousePointer = 99 Then
                    If Not PropMouseIcon Is Nothing Then
                        If PropMouseIcon.Handle <> 0 Then
                            SetCursor PropMouseIcon.Handle
                            Handled = True
                            IWinSubclass_WndProc = 1
                            Exit Function
                        End If
                    End If
                Else
                    Dim hCur As Long
                    hCur = LoadCursor(0&, ByVal MousePointerID(PropMousePointer))
                    If hCur <> 0 Then
                        SetCursor hCur
                        Handled = True
                        IWinSubclass_WndProc = 1
                        Exit Function
                    End If
                End If
            End If
        End If
    Case WM_CONTEXTMENU
        If wParam = UserControl.hWnd Then
            Dim P As POINTAPI
            P.X = Get_X_lParam(lParam)
            P.Y = Get_Y_lParam(lParam)
            If P.X = -1 And P.Y = -1 Then
                RaiseEvent ContextMenu(-1, -1)
            Else
                ScreenToClient UserControl.hWnd, P
                RaiseEvent ContextMenu(UserControl.ScaleX(P.X, vbPixels, vbContainerPosition), UserControl.ScaleY(P.Y, vbPixels, vbContainerPosition))
            End If
            Handled = True
            IWinSubclass_WndProc = 0
            Exit Function
        End If
    Case WM_MOUSELEAVE
        If GDIPictureBoxMouseOver = True Then
            GDIPictureBoxMouseOver = False
            RaiseEvent MouseLeave
        End If
End Select
Handled = False
End Function
