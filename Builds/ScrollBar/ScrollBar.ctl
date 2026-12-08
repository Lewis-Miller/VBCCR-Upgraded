VERSION 5.00
Begin VB.UserControl ScrollBar 
   Alignable       =   -1  'True
   ClientHeight    =   315
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   DataBindingBehavior=   1  'vbSimpleBound
   HasDC           =   0   'False
   PropertyPages   =   "ScrollBar.ctx":0000
   ScaleHeight     =   21
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   160
   ToolboxBitmap   =   "ScrollBar.ctx":002B
End
Attribute VB_Name = "ScrollBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
#If False Then
Private ScbOrientationHorizontal, ScbOrientationVertical
#End If
Public Enum ScbOrientationConstants
    ScbOrientationHorizontal = 0
    ScbOrientationVertical = 1
End Enum
Private Type POINTAPI
    X As Long
    Y As Long
End Type
Private Type SCROLLINFO
    cbSize As Long
    fMask As Long
    nMin As Long
    nMax As Long
    nPage As Long
    nPos As Long
    nTrackPos As Long
End Type
Public Event Click()
Attribute Click.VB_Description = "Occurs when the user presses and then releases a mouse button over an object."
Attribute Click.VB_UserMemId = -600
Public Event Scroll()
Attribute Scroll.VB_Description = "Occurs while the scroll box is being dragged or the control is scrolling via wheel input."
Public Event Change()
Attribute Change.VB_Description = "Occurs after the value of the scroll bar has changed."
Public Event ContextMenu(ByVal X As Single, ByVal Y As Single)
Attribute ContextMenu.VB_Description = "Occurs when the user clicked the right mouse button or types SHIFT + F10."
Public Event PreviewKeyDown(ByVal KeyCode As Integer, ByRef IsInputKey As Boolean)
Attribute PreviewKeyDown.VB_Description = "Occurs before the KeyDown event."
Public Event PreviewKeyUp(ByVal KeyCode As Integer, ByRef IsInputKey As Boolean)
Attribute PreviewKeyUp.VB_Description = "Occurs before the KeyUp event."
Public Event KeyDown(KeyCode As Integer, Shift As Integer)
Attribute KeyDown.VB_Description = "Occurs when the user presses a key while an object has the focus."
Attribute KeyDown.VB_UserMemId = -602
Public Event KeyUp(KeyCode As Integer, Shift As Integer)
Attribute KeyUp.VB_Description = "Occurs when the user releases a key while an object has the focus."
Attribute KeyUp.VB_UserMemId = -604
Public Event KeyPress(KeyChar As Integer)
Attribute KeyPress.VB_Description = "Occurs when the user presses and releases a character key."
Attribute KeyPress.VB_UserMemId = -603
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
Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExW" (ByVal dwExStyle As Long, ByVal lpClassName As Long, ByVal lpWindowName As Long, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByRef lpParam As Any) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Private Declare Function SetFocusAPI Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function MoveWindow Lib "user32" (ByVal hWnd As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
Private Declare Function LockWindowUpdate Lib "user32" (ByVal hWndLock As Long) As Long
Private Declare Function EnableWindow Lib "user32" (ByVal hWnd As Long, ByVal fEnable As Long) As Long
Private Declare Function EnableScrollBar Lib "user32" (ByVal hWnd As Long, ByVal wSBflags As Long, ByVal wArrows As Long) As Long
Private Declare Function SetScrollInfo Lib "user32" (ByVal hWnd As Long, ByVal fnBar As Long, ByRef lpsi As SCROLLINFO, ByVal fRedraw As Long) As Long
Private Declare Function GetScrollInfo Lib "user32" (ByVal hWnd As Long, ByVal fnBar As Long, ByRef lpsi As SCROLLINFO) As Long
Private Declare Function RedrawWindow Lib "user32" (ByVal hWnd As Long, ByVal lprcUpdate As Long, ByVal hrgnUpdate As Long, ByVal fuRedraw As Long) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoW" (ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As Any, ByVal fuWinIni As Long) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, ByRef lpPoint As POINTAPI) As Long
Private Declare Function LoadCursor Lib "user32" Alias "LoadCursorW" (ByVal hInstance As Long, ByVal lpCursorName As Any) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Const RDW_UPDATENOW As Long = &H100, RDW_INVALIDATE As Long = &H1, RDW_ERASE As Long = &H4, RDW_ALLCHILDREN As Long = &H80
Private Const WS_VISIBLE As Long = &H10000000
Private Const WS_CHILD As Long = &H40000000
Private Const WS_TABSTOP As Long = &H10000
Private Const WS_EX_LAYOUTRTL As Long = &H400000
Private Const SW_HIDE As Long = &H0
Private Const SBS_HORZ As Long = &H0
Private Const SBS_VERT As Long = &H1
Private Const SB_CTL As Long = 2
Private Const ESB_ENABLE_BOTH As Long = &H0
Private Const ESB_DISABLE_BOTH As Long = &H3
Private Const SIF_RANGE As Long = &H1
Private Const SIF_PAGE As Long = &H2
Private Const SIF_POS As Long = &H4
Private Const SIF_DISABLENOSCROLL As Long = &H8
Private Const SIF_TRACKPOS As Long = &H10
Private Const SIF_ALL As Long = (SIF_RANGE Or SIF_PAGE Or SIF_POS Or SIF_TRACKPOS)
Private Const SB_LINEUP As Long = 0
Private Const SB_LINEDOWN As Long = 1
Private Const SB_PAGEUP As Long = 2
Private Const SB_PAGEDOWN As Long = 3
Private Const SB_THUMBPOSITION As Long = 4
Private Const SB_THUMBTRACK As Long = 5
Private Const SB_TOP As Long = 6
Private Const SB_BOTTOM As Long = 7
Private Const SB_ENDSCROLL As Long = 8
Private Const WM_DESTROY As Long = &H2
Private Const WM_SETFOCUS As Long = &H7
Private Const WM_KILLFOCUS As Long = &H8
Private Const WM_SHOWWINDOW As Long = &H18
Private Const WM_SETCURSOR As Long = &H20, HTCLIENT As Long = 1
Private Const WM_CONTEXTMENU As Long = &H7B
Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101
Private Const WM_CHAR As Long = &H102
Private Const WM_SYSKEYDOWN As Long = &H104
Private Const WM_SYSKEYUP As Long = &H105
Private Const WM_UNICHAR As Long = &H109, UNICODE_NOCHAR As Long = &HFFFF&
Private Const WM_IME_CHAR As Long = &H286
Private Const WM_HSCROLL As Long = &H114
Private Const WM_VSCROLL As Long = &H115
Private Const WM_MOUSEMOVE As Long = &H200
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_RBUTTONUP As Long = &H205
Private Const WM_MBUTTONDOWN As Long = &H207
Private Const WM_MBUTTONUP As Long = &H208
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WM_MOUSEHWHEEL As Long = &H20E
Private Const WM_MOUSELEAVE As Long = &H2A3
Private Const WHEEL_DELTA As Long = 120
Private Const WHEEL_PAGESCROLL As Long = (-1)
Private Const SPI_GETWHEELSCROLLLINES As Long = &H68
Private Const SM_CXVSCROLL As Long = 2
Private Const SM_CYHSCROLL As Long = 3
Private Const SCALED_RANGE_MAX As Double = 1000000000#
Private Const MAX_WIN32_SPAN As Double = 2147483647#
Implements IWinSubclass
Implements OLEGuids.IObjectSafety
Implements OLEGuids.IOleInPlaceActiveObjectVB
Implements OLEGuids.IPerPropertyBrowsingVB
Private ScrollBarHandle As Long
Private ScrollBarCharCodeCache As Long
Private ScrollBarIsClick As Boolean
Private ScrollBarMouseOver As Boolean
Private ScrollBarDesignMode As Boolean
Private ScrollBarTracking As Boolean
Private ScrollBarTrackStartValue As Long
Private ScrollBarScaled As Boolean
Private ScrollBarWheelDelta As Long
Private ScrollBarHWheelDelta As Long
Private DispIDMousePointer As Long
Private PropVisualStyles As Boolean
Private PropMousePointer As Integer, PropMouseIcon As IPictureDisp
Private PropMouseTrack As Boolean
Private PropRightToLeft As Boolean
Private PropRightToLeftLayout As Boolean
Private PropRightToLeftMode As CCRightToLeftModeConstants
Private PropOrientation As ScbOrientationConstants
Private PropMin As Long, PropMax As Long
Private PropPage As Long
Private PropValue As Long
Private PropSmallChange As Long, PropLargeChange As Long
Private PropLiveScroll As Boolean
Private PropDisableNoScroll As Boolean
Private PropMouseWheel As Boolean
Private PropWheelLines As Long

Private Sub IObjectSafety_GetInterfaceSafetyOptions(ByRef riid As OLEGuids.OLECLSID, ByRef pdwSupportedOptions As Long, ByRef pdwEnabledOptions As Long)
Const INTERFACESAFE_FOR_UNTRUSTED_CALLER As Long = &H1, INTERFACESAFE_FOR_UNTRUSTED_DATA As Long = &H2
pdwSupportedOptions = INTERFACESAFE_FOR_UNTRUSTED_CALLER Or INTERFACESAFE_FOR_UNTRUSTED_DATA
pdwEnabledOptions = INTERFACESAFE_FOR_UNTRUSTED_CALLER Or INTERFACESAFE_FOR_UNTRUSTED_DATA
End Sub

Private Sub IObjectSafety_SetInterfaceSafetyOptions(ByRef riid As OLEGuids.OLECLSID, ByVal dwOptionsSetMask As Long, ByVal dwEnabledOptions As Long)
End Sub

Private Sub IOleInPlaceActiveObjectVB_TranslateAccelerator(ByRef Handled As Boolean, ByRef RetVal As Long, ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal Shift As Long)
If wMsg = WM_KEYDOWN Or wMsg = WM_KEYUP Then
    Dim KeyCode As Integer, IsInputKey As Boolean
    KeyCode = wParam And &HFF&
    If wMsg = WM_KEYDOWN Then
        RaiseEvent PreviewKeyDown(KeyCode, IsInputKey)
    ElseIf wMsg = WM_KEYUP Then
        RaiseEvent PreviewKeyUp(KeyCode, IsInputKey)
    End If
    Select Case KeyCode
        Case vbKeyUp, vbKeyDown, vbKeyLeft, vbKeyRight, vbKeyPageDown, vbKeyPageUp, vbKeyHome, vbKeyEnd
            SendMessage hWnd, wMsg, wParam, ByVal lParam
            Handled = True
        Case vbKeyTab, vbKeyReturn, vbKeyEscape
            If IsInputKey = True Then
                SendMessage hWnd, wMsg, wParam, ByVal lParam
                Handled = True
            End If
    End Select
End If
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
Call SetVTableHandling(Me, VTableInterfaceInPlaceActiveObject)
Call SetVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
End Sub

Private Sub UserControl_InitProperties()
If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
On Error Resume Next
ScrollBarDesignMode = Not Ambient.UserMode
On Error GoTo 0
PropVisualStyles = True
PropMousePointer = 0: Set PropMouseIcon = Nothing
PropMouseTrack = False
PropRightToLeft = Ambient.RightToLeft
PropRightToLeftLayout = False
PropRightToLeftMode = CCRightToLeftModeVBAME
If PropRightToLeft = True Then Me.RightToLeft = True
PropOrientation = ScbOrientationHorizontal
PropMin = 0
PropMax = 100
PropPage = 0
PropValue = 0
PropSmallChange = 1
PropLargeChange = 10
PropLiveScroll = True
PropDisableNoScroll = False
PropMouseWheel = True
PropWheelLines = 0
Call CreateScrollBar
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
On Error Resume Next
ScrollBarDesignMode = Not Ambient.UserMode
On Error GoTo 0
With PropBag
PropVisualStyles = .ReadProperty("VisualStyles", True)
Me.Enabled = .ReadProperty("Enabled", True)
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
PropRightToLeft = .ReadProperty("RightToLeft", False)
PropRightToLeftLayout = .ReadProperty("RightToLeftLayout", False)
PropRightToLeftMode = .ReadProperty("RightToLeftMode", CCRightToLeftModeVBAME)
Select Case PropRightToLeftMode
    Case CCRightToLeftModeNoControl, CCRightToLeftModeVBAME, CCRightToLeftModeSystemLocale, CCRightToLeftModeUserLocale, CCRightToLeftModeOSLanguage
    Case Else
        PropRightToLeftMode = CCRightToLeftModeVBAME
End Select
If PropRightToLeft = True Then Me.RightToLeft = True
PropOrientation = .ReadProperty("Orientation", ScbOrientationHorizontal)
If PropOrientation <> ScbOrientationHorizontal And PropOrientation <> ScbOrientationVertical Then
    PropOrientation = ScbOrientationHorizontal
End If
PropMin = .ReadProperty("Min", 0)
PropMax = .ReadProperty("Max", 100)
If PropMax < PropMin Then PropMax = PropMin
PropPage = .ReadProperty("Page", 0)
If PropPage < 0 Then PropPage = 0
PropValue = ClampValue(CDbl(.ReadProperty("Value", 0)))
PropSmallChange = .ReadProperty("SmallChange", 1)
If PropSmallChange < 1 Then PropSmallChange = 1
PropLargeChange = .ReadProperty("LargeChange", 10)
If PropLargeChange < 1 Then PropLargeChange = 1
PropLiveScroll = .ReadProperty("LiveScroll", True)
PropDisableNoScroll = .ReadProperty("DisableNoScroll", False)
PropMouseWheel = .ReadProperty("MouseWheel", True)
PropWheelLines = .ReadProperty("WheelLines", 0)
If PropWheelLines < 0 Then PropWheelLines = 0
End With
Call CreateScrollBar
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
With PropBag
.WriteProperty "VisualStyles", PropVisualStyles, True
.WriteProperty "Enabled", Me.Enabled, True
.WriteProperty "OLEDropMode", Me.OLEDropMode, vbOLEDropNone
.WriteProperty "MousePointer", PropMousePointer, 0
.WriteProperty "MouseIcon", PropMouseIcon, Nothing
.WriteProperty "MouseTrack", PropMouseTrack, False
.WriteProperty "RightToLeft", PropRightToLeft, False
.WriteProperty "RightToLeftLayout", PropRightToLeftLayout, False
.WriteProperty "RightToLeftMode", PropRightToLeftMode, CCRightToLeftModeVBAME
.WriteProperty "Orientation", PropOrientation, ScbOrientationHorizontal
.WriteProperty "Min", PropMin, 0
.WriteProperty "Max", PropMax, 100
.WriteProperty "Page", PropPage, 0
.WriteProperty "Value", PropValue, 0
.WriteProperty "SmallChange", PropSmallChange, 1
.WriteProperty "LargeChange", PropLargeChange, 10
.WriteProperty "LiveScroll", PropLiveScroll, True
.WriteProperty "DisableNoScroll", PropDisableNoScroll, False
.WriteProperty "MouseWheel", PropMouseWheel, True
.WriteProperty "WheelLines", PropWheelLines, 0
End With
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
With UserControl
If DPICorrectionFactor() <> 1 Then Call SyncObjectRectsToContainer(Me)
If ScrollBarHandle <> 0 Then MoveWindow ScrollBarHandle, 0, 0, .ScaleWidth, .ScaleHeight, 1
If DPICorrectionFactor() <> 1 Then Call SyncObjectRectsToContainer(Me)
End With
InProc = False
End Sub

Private Sub UserControl_Hide()
Call DeActivateIPAO(Me)
End Sub

Private Sub UserControl_Terminate()
Call DeActivateIPAO(Me)
Call RemoveVTableHandling(Me, VTableInterfaceInPlaceActiveObject)
Call RemoveVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
Call DestroyScrollBar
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
Attribute Drag.VB_Description = "Begins, ends, or cancels a drag operation of any object except Line, Menu, Shape, and Timer."
If IsMissing(Action) Then Extender.Drag Else Extender.Drag Action
End Sub

Public Sub SetFocus()
Attribute SetFocus.VB_Description = "Moves the focus to the specified object."
Extender.SetFocus
End Sub

Public Property Get Align() As Integer
Attribute Align.VB_Description = "Returns/sets a value that determines where an object is displayed on a form."
Align = Extender.Align
End Property

Public Property Let Align(ByVal Value As Integer)
Extender.Align = Value
End Property

Public Property Get Object() As Object
Attribute Object.VB_Description = "Returns an object in a control."
Set Object = Me
End Property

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

Public Property Get Focused() As Boolean
Attribute Focused.VB_Description = "Returns True if the underlying scroll bar window has keyboard focus."
Focused = CBool(ScrollBarHandle <> 0 And GetFocus() = ScrollBarHandle)
End Property

Public Sub ZOrder(Optional ByRef Position As Variant)
Attribute ZOrder.VB_Description = "Places a specified object at the front or back of the z-order within its graphical level."
If IsMissing(Position) Then Extender.ZOrder Else Extender.ZOrder Position
End Sub

Public Property Get hWnd() As Long
Attribute hWnd.VB_Description = "Returns a handle to the underlying Win32 SCROLLBAR window."
Attribute hWnd.VB_UserMemId = -515
hWnd = ScrollBarHandle
End Property

Public Property Get hWndUserControl() As Long
Attribute hWndUserControl.VB_Description = "Returns a handle to the container UserControl window."
hWndUserControl = UserControl.hWnd
End Property

Public Property Get VisualStyles() As Boolean
Attribute VisualStyles.VB_Description = "Returns/sets a value that determines whether visual styles are enabled. Requires comctl32.dll version 6.0 or higher."
VisualStyles = PropVisualStyles
End Property

Public Property Let VisualStyles(ByVal Value As Boolean)
PropVisualStyles = Value
If ScrollBarHandle <> 0 And EnabledVisualStyles() = True Then
    If PropVisualStyles = True Then
        ActivateVisualStyles ScrollBarHandle
    Else
        RemoveVisualStyles ScrollBarHandle
    End If
    Me.Refresh
End If
UserControl.PropertyChanged "VisualStyles"
End Property

Public Property Get Enabled() As Boolean
Attribute Enabled.VB_Description = "Returns/sets a value that determines whether an object can respond to user-generated events."
Attribute Enabled.VB_UserMemId = -514
Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
UserControl.Enabled = Value
If ScrollBarHandle <> 0 Then
    EnableWindow ScrollBarHandle, IIf(Value = True, 1, 0)
    EnableScrollBar ScrollBarHandle, SB_CTL, IIf(Value = True, ESB_ENABLE_BOTH, ESB_DISABLE_BOTH)
End If
UserControl.PropertyChanged "Enabled"
End Property

Public Property Get OLEDropMode() As OLEDropModeConstants
Attribute OLEDropMode.VB_Description = "Returns/sets whether this object can act as an OLE drop target."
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
Attribute MouseIcon.VB_Description = "Returns/sets a custom mouse icon."
Set MouseIcon = PropMouseIcon
End Property

Public Property Let MouseIcon(ByVal Value As IPictureDisp)
Set Me.MouseIcon = Value
End Property

Public Property Set MouseIcon(ByVal Value As IPictureDisp)
If Value Is Nothing Then
    Set PropMouseIcon = Nothing
Else
    If Value.Type = vbPicTypeIcon Or Value.Handle = 0 Then
        Set PropMouseIcon = Value
    Else
        If ScrollBarDesignMode = True Then
            MsgBox "Invalid property value", vbCritical + vbOKOnly
            Exit Property
        Else
            Err.Raise 380
        End If
    End If
End If
UserControl.PropertyChanged "MouseIcon"
End Property

Public Property Get MouseTrack() As Boolean
Attribute MouseTrack.VB_Description = "Returns/sets whether mouse events occur when the mouse pointer enters or leaves the control."
MouseTrack = PropMouseTrack
End Property

Public Property Let MouseTrack(ByVal Value As Boolean)
PropMouseTrack = Value
UserControl.PropertyChanged "MouseTrack"
End Property

Public Property Get RightToLeft() As Boolean
Attribute RightToLeft.VB_Description = "Determines text display direction and control visual appearance on a bidirectional system."
Attribute RightToLeft.VB_UserMemId = -611
RightToLeft = PropRightToLeft
End Property

Public Property Let RightToLeft(ByVal Value As Boolean)
PropRightToLeft = Value
UserControl.RightToLeft = PropRightToLeft
Call ComCtlsCheckRightToLeft(PropRightToLeft, UserControl.RightToLeft, PropRightToLeftMode)
Dim dwMask As Long
If ScrollBarDesignMode = False Then
    If PropRightToLeft = True And PropRightToLeftLayout = True Then dwMask = WS_EX_LAYOUTRTL
    Call ComCtlsSetRightToLeft(UserControl.hWnd, dwMask)
End If
If ScrollBarHandle <> 0 Then Call ReCreateScrollBar
UserControl.PropertyChanged "RightToLeft"
End Property

Public Property Get RightToLeftLayout() As Boolean
Attribute RightToLeftLayout.VB_Description = "Returns/sets a value indicating if right-to-left mirror placement is turned on."
RightToLeftLayout = PropRightToLeftLayout
End Property

Public Property Let RightToLeftLayout(ByVal Value As Boolean)
PropRightToLeftLayout = Value
Me.RightToLeft = PropRightToLeft
UserControl.PropertyChanged "RightToLeftLayout"
End Property

Public Property Get RightToLeftMode() As CCRightToLeftModeConstants
Attribute RightToLeftMode.VB_Description = "Returns/sets the right-to-left mode."
RightToLeftMode = PropRightToLeftMode
End Property

Public Property Let RightToLeftMode(ByVal Value As CCRightToLeftModeConstants)
Select Case Value
    Case CCRightToLeftModeNoControl, CCRightToLeftModeVBAME, CCRightToLeftModeSystemLocale, CCRightToLeftModeUserLocale, CCRightToLeftModeOSLanguage
        PropRightToLeftMode = Value
    Case Else
        Err.Raise 380
End Select
Me.RightToLeft = PropRightToLeft
UserControl.PropertyChanged "RightToLeftMode"
End Property

Public Property Get Orientation() As ScbOrientationConstants
Attribute Orientation.VB_Description = "Returns/sets whether the scroll bar is horizontal or vertical."
Orientation = PropOrientation
End Property

Public Property Let Orientation(ByVal Value As ScbOrientationConstants)
Select Case Value
    Case ScbOrientationHorizontal, ScbOrientationVertical
        If PropOrientation <> Value Then
            PropOrientation = Value
            If ScrollBarHandle <> 0 Then Call ReCreateScrollBar
        End If
    Case Else
        Err.Raise 380
End Select
UserControl.PropertyChanged "Orientation"
End Property

Public Property Get Min() As Long
Attribute Min.VB_Description = "Returns/sets the minimum 32-bit scroll position."
Min = PropMin
End Property

Public Property Let Min(ByVal Value As Long)
If Value <= PropMax Then
    Dim OldVal As Long
    OldVal = PropValue
    PropMin = Value
    PropValue = ClampValue(CDbl(PropValue))
    If ScrollBarHandle <> 0 Then Call SyncScrollInfo(True)
    UserControl.PropertyChanged "Min"
    If PropValue <> OldVal Then
        UserControl.PropertyChanged "Value"
        On Error Resume Next
        UserControl.Extender.DataChanged = True
        On Error GoTo 0
        RaiseEvent Change
    End If
Else
    If ScrollBarDesignMode = True Then
        MsgBox "Invalid property value", vbCritical + vbOKOnly
        Exit Property
    Else
        Err.Raise 380
    End If
End If
End Property

Public Property Get Max() As Long
Attribute Max.VB_Description = "Returns/sets the maximum 32-bit scroll position."
Max = PropMax
End Property

Public Property Let Max(ByVal Value As Long)
If Value >= PropMin Then
    Dim OldVal As Long
    OldVal = PropValue
    PropMax = Value
    PropValue = ClampValue(CDbl(PropValue))
    If ScrollBarHandle <> 0 Then Call SyncScrollInfo(True)
    UserControl.PropertyChanged "Max"
    If PropValue <> OldVal Then
        UserControl.PropertyChanged "Value"
        On Error Resume Next
        UserControl.Extender.DataChanged = True
        On Error GoTo 0
        RaiseEvent Change
    End If
Else
    If ScrollBarDesignMode = True Then
        MsgBox "Invalid property value", vbCritical + vbOKOnly
        Exit Property
    Else
        Err.Raise 380
    End If
End If
End Property

Public Property Get Page() As Long
Attribute Page.VB_Description = "Returns/sets the proportional page size (nPage) for 32-bit thumb sizing."
Page = PropPage
End Property

Public Property Let Page(ByVal Value As Long)
If Value >= 0 Then
    Dim OldVal As Long
    OldVal = PropValue
    PropPage = Value
    PropValue = ClampValue(CDbl(PropValue))
    If ScrollBarHandle <> 0 Then Call SyncScrollInfo(True)
    UserControl.PropertyChanged "Page"
    If PropValue <> OldVal Then
        UserControl.PropertyChanged "Value"
        On Error Resume Next
        UserControl.Extender.DataChanged = True
        On Error GoTo 0
        RaiseEvent Change
    End If
Else
    If ScrollBarDesignMode = True Then
        MsgBox "Invalid property value", vbCritical + vbOKOnly
        Exit Property
    Else
        Err.Raise 380
    End If
End If
End Property

Public Property Get Value() As Long
Attribute Value.VB_Description = "Returns/sets the current 32-bit scroll position."
Attribute Value.VB_UserMemId = 0
Attribute Value.VB_MemberFlags = "123c"
Value = PropValue
End Property

Public Property Let Value(ByVal NewValue As Long)
Dim Clamped As Long, Changed As Boolean
Clamped = ClampValue(CDbl(NewValue))
Changed = CBool(PropValue <> Clamped)
If Changed = True Then
    If CanPropertyChange("Value") = False Then Exit Property
End If
PropValue = Clamped
If ScrollBarHandle <> 0 Then Call SyncScrollInfo(True)
If Changed = True Then
    UserControl.PropertyChanged "Value"
    On Error Resume Next
    UserControl.Extender.DataChanged = True
    On Error GoTo 0
    RaiseEvent Change
End If
End Property

Public Property Get SmallChange() As Long
Attribute SmallChange.VB_Description = "Returns/sets the amount of change when clicking a scroll arrow or using arrow keys."
SmallChange = PropSmallChange
End Property

Public Property Let SmallChange(ByVal Value As Long)
If Value >= 1 Then
    PropSmallChange = Value
Else
    If ScrollBarDesignMode = True Then
        MsgBox "Invalid property value", vbCritical + vbOKOnly
        Exit Property
    Else
        Err.Raise 380
    End If
End If
UserControl.PropertyChanged "SmallChange"
End Property

Public Property Get LargeChange() As Long
Attribute LargeChange.VB_Description = "Returns/sets the amount of change when clicking the scroll shaft or pressing Page Up / Page Down."
LargeChange = PropLargeChange
End Property

Public Property Let LargeChange(ByVal Value As Long)
If Value >= 1 Then
    PropLargeChange = Value
Else
    If ScrollBarDesignMode = True Then
        MsgBox "Invalid property value", vbCritical + vbOKOnly
        Exit Property
    Else
        Err.Raise 380
    End If
End If
UserControl.PropertyChanged "LargeChange"
End Property

Public Property Get LiveScroll() As Boolean
Attribute LiveScroll.VB_Description = "Returns/sets whether Value updates and Scroll fires continuously while dragging the thumb."
LiveScroll = PropLiveScroll
End Property

Public Property Let LiveScroll(ByVal Value As Boolean)
PropLiveScroll = Value
UserControl.PropertyChanged "LiveScroll"
End Property

Public Property Get DisableNoScroll() As Boolean
Attribute DisableNoScroll.VB_Description = "Returns/sets whether the scroll bar appears disabled rather than hiding when no scrolling is possible."
DisableNoScroll = PropDisableNoScroll
End Property

Public Property Let DisableNoScroll(ByVal Value As Boolean)
PropDisableNoScroll = Value
If ScrollBarHandle <> 0 Then Call SyncScrollInfo(True)
UserControl.PropertyChanged "DisableNoScroll"
End Property

Public Property Get MouseWheel() As Boolean
Attribute MouseWheel.VB_Description = "Returns/sets whether mouse wheel input scrolls this control."
MouseWheel = PropMouseWheel
End Property

Public Property Let MouseWheel(ByVal Value As Boolean)
PropMouseWheel = Value
UserControl.PropertyChanged "MouseWheel"
End Property

Public Property Get WheelLines() As Long
Attribute WheelLines.VB_Description = "Returns/sets lines per wheel detent (0 uses the Windows SPI_GETWHEELSCROLLLINES setting)."
WheelLines = PropWheelLines
End Property

Public Property Let WheelLines(ByVal Value As Long)
If Value >= 0 Then
    PropWheelLines = Value
Else
    If ScrollBarDesignMode = True Then
        MsgBox "Invalid property value", vbCritical + vbOKOnly
        Exit Property
    Else
        Err.Raise 380
    End If
End If
UserControl.PropertyChanged "WheelLines"
End Property

Public Property Get MaxScrollValue() As Long
Attribute MaxScrollValue.VB_Description = "Returns the effective maximum scroll position (Max - Page + 1 when Page > 0)."
Attribute MaxScrollValue.VB_MemberFlags = "400"
MaxScrollValue = EffectiveMax()
End Property

Public Property Get IdealSize() As Single
Attribute IdealSize.VB_Description = "Returns the standard system height (horizontal) or width (vertical) for this scroll bar."
Attribute IdealSize.VB_MemberFlags = "400"
If PropOrientation = ScbOrientationHorizontal Then
    IdealSize = UserControl.ScaleY(GetSystemMetrics(SM_CYHSCROLL), vbPixels, vbContainerSize)
Else
    IdealSize = UserControl.ScaleX(GetSystemMetrics(SM_CXVSCROLL), vbPixels, vbContainerSize)
End If
End Property

Public Sub SetRange(ByVal MinValue As Long, ByVal MaxValue As Long, Optional ByVal PageSize As Long = -1)
Attribute SetRange.VB_Description = "Atomically updates Min, Max, and optionally Page, clamping Value to the new effective range."
If MinValue > MaxValue Or PageSize < -1 Then Err.Raise 380
Dim OldVal As Long
OldVal = PropValue
If PropMin <> MinValue Then
    PropMin = MinValue
    UserControl.PropertyChanged "Min"
End If
If PropMax <> MaxValue Then
    PropMax = MaxValue
    UserControl.PropertyChanged "Max"
End If
If PageSize >= 0 And PropPage <> PageSize Then
    PropPage = PageSize
    UserControl.PropertyChanged "Page"
End If
PropValue = ClampValue(CDbl(PropValue))
If ScrollBarHandle <> 0 Then Call SyncScrollInfo(True)
If PropValue <> OldVal Then
    UserControl.PropertyChanged "Value"
    On Error Resume Next
    UserControl.Extender.DataChanged = True
    On Error GoTo 0
    RaiseEvent Change
End If
End Sub

Public Sub Refresh()
Attribute Refresh.VB_Description = "Forces a complete repaint of the control."
Attribute Refresh.VB_UserMemId = -550
UserControl.Refresh
RedrawWindow UserControl.hWnd, 0, 0, RDW_UPDATENOW Or RDW_INVALIDATE Or RDW_ERASE Or RDW_ALLCHILDREN
End Sub

Private Function EffectiveMax() As Long
If PropPage <= 0 Then
    EffectiveMax = PropMax
Else
    Dim DblEff As Double
    DblEff = CDbl(PropMax) - CDbl(PropPage) + 1#
    If DblEff < CDbl(PropMin) Then
        EffectiveMax = PropMin
    Else
        EffectiveMax = CLng(DblEff)
    End If
End If
End Function

Private Function ClampValue(ByVal DblVal As Double) As Long
Dim DblMin As Double, DblMax As Double
DblMin = CDbl(PropMin)
DblMax = CDbl(EffectiveMax())
If DblVal <= DblMin Then
    ClampValue = PropMin
ElseIf DblVal >= DblMax Then
    ClampValue = CLng(DblMax)
Else
    ClampValue = CLng(DblVal)
End If
End Function

Private Sub SyncScrollInfo(ByVal Redraw As Boolean)
If ScrollBarHandle = 0 Then Exit Sub
Dim SI As SCROLLINFO, Span As Double
SI.cbSize = LenB(SI)
SI.fMask = SIF_RANGE Or SIF_PAGE Or SIF_POS
If PropDisableNoScroll = True Then SI.fMask = SI.fMask Or SIF_DISABLENOSCROLL
Span = CDbl(PropMax) - CDbl(PropMin)
If Span <= MAX_WIN32_SPAN Then
    ScrollBarScaled = False
    SI.nMin = PropMin
    SI.nMax = PropMax
    SI.nPage = PropPage
    SI.nPos = PropValue
Else
    ScrollBarScaled = True
    SI.nMin = 0
    SI.nMax = CLng(SCALED_RANGE_MAX)
    If PropPage <= 0 Then
        SI.nPage = 0
    Else
        Dim DblScaledPage As Double
        DblScaledPage = (CDbl(PropPage) / Span) * SCALED_RANGE_MAX
        If DblScaledPage < 1# Then
            DblScaledPage = 1#
        ElseIf DblScaledPage > (SCALED_RANGE_MAX + 1#) Then
            DblScaledPage = SCALED_RANGE_MAX + 1#
        End If
        SI.nPage = CLng(DblScaledPage)
    End If
    Dim DblLogicalEffSpan As Double, DblNativeEffMax As Double
    If SI.nPage <= 0 Then
        DblNativeEffMax = SCALED_RANGE_MAX
    Else
        DblNativeEffMax = SCALED_RANGE_MAX - CDbl(SI.nPage) + 1#
        If DblNativeEffMax < 0# Then DblNativeEffMax = 0#
    End If
    DblLogicalEffSpan = CDbl(EffectiveMax()) - CDbl(PropMin)
    If DblLogicalEffSpan <= 0# Or DblNativeEffMax <= 0# Or PropValue <= PropMin Then
        SI.nPos = 0
    ElseIf PropValue >= EffectiveMax() Then
        SI.nPos = CLng(DblNativeEffMax)
    Else
        SI.nPos = CLng(((CDbl(PropValue) - CDbl(PropMin)) / DblLogicalEffSpan) * DblNativeEffMax)
    End If
End If
SetScrollInfo ScrollBarHandle, SB_CTL, SI, IIf(Redraw = True, 1, 0)
If UserControl.Enabled = False Then EnableScrollBar ScrollBarHandle, SB_CTL, ESB_DISABLE_BOTH
End Sub

Private Function ReadTrackPos32(Optional ByVal MsgTrackPos16 As Long = 0) As Long
If ScrollBarHandle = 0 Then
    ReadTrackPos32 = PropValue
    Exit Function
End If
Dim SI As SCROLLINFO
SI.cbSize = LenB(SI)
SI.fMask = SIF_TRACKPOS Or SIF_PAGE Or SIF_RANGE
If GetScrollInfo(ScrollBarHandle, SB_CTL, SI) = 0 Then
    ReadTrackPos32 = PropValue
    Exit Function
End If
If ScrollBarScaled = False Then
    If SI.nTrackPos = PropValue And MsgTrackPos16 <> 0 And (CDbl(PropMax) - CDbl(PropMin)) <= 32767# Then
        ReadTrackPos32 = ClampValue(CDbl(MsgTrackPos16))
    Else
        ReadTrackPos32 = ClampValue(CDbl(SI.nTrackPos))
    End If
Else
    Dim DblNativeEffMax As Double, DblLogicalEffSpan As Double
    If SI.nPage <= 0 Then
        DblNativeEffMax = SCALED_RANGE_MAX
    Else
        DblNativeEffMax = SCALED_RANGE_MAX - CDbl(SI.nPage) + 1#
        If DblNativeEffMax < 0# Then DblNativeEffMax = 0#
    End If
    DblLogicalEffSpan = CDbl(EffectiveMax()) - CDbl(PropMin)
    If SI.nTrackPos <= 0 Or DblNativeEffMax <= 0# Or DblLogicalEffSpan <= 0# Then
        ReadTrackPos32 = PropMin
    ElseIf CDbl(SI.nTrackPos) >= DblNativeEffMax Then
        ReadTrackPos32 = EffectiveMax()
    Else
        ReadTrackPos32 = ClampValue(CDbl(PropMin) + (CDbl(SI.nTrackPos) / DblNativeEffMax) * DblLogicalEffSpan)
    End If
End If
End Function

Private Sub CreateScrollBar()
If ScrollBarHandle <> 0 Then Exit Sub
Dim dwStyle As Long, dwExStyle As Long
dwStyle = WS_CHILD Or WS_VISIBLE Or WS_TABSTOP
If PropRightToLeft = True And PropRightToLeftLayout = True Then dwExStyle = dwExStyle Or WS_EX_LAYOUTRTL
If PropOrientation = ScbOrientationVertical Then
    dwStyle = dwStyle Or SBS_VERT
Else
    dwStyle = dwStyle Or SBS_HORZ
End If
If ScrollBarDesignMode = False Then
    Call SubclassAttach(UserControl.hWnd, Me, 2)
End If
ScrollBarHandle = CreateWindowEx(dwExStyle, StrPtr("SCROLLBAR"), 0, dwStyle, 0, 0, UserControl.ScaleWidth, UserControl.ScaleHeight, UserControl.hWnd, 0, App.hInstance, ByVal 0&)
PropValue = ClampValue(CDbl(PropValue))
If ScrollBarHandle <> 0 Then
    Call SyncScrollInfo(True)
    Me.VisualStyles = PropVisualStyles
    Me.Enabled = UserControl.Enabled
    If ScrollBarDesignMode = False Then Call SubclassAttach(ScrollBarHandle, Me, 1)
End If
End Sub

Private Sub ReCreateScrollBar()
Dim HasFocus As Boolean
HasFocus = CBool(ScrollBarHandle <> 0 And GetFocus() = ScrollBarHandle)
If ScrollBarDesignMode = False Then
    Dim Locked As Boolean
    Locked = CBool(LockWindowUpdate(UserControl.hWnd) <> 0)
    Call DestroyScrollBar
    Call CreateScrollBar
    Call UserControl_Resize
    If HasFocus = True And ScrollBarHandle <> 0 Then SetFocusAPI ScrollBarHandle
    If Locked = True Then LockWindowUpdate 0
    Me.Refresh
Else
    Call DestroyScrollBar
    Call CreateScrollBar
    Call UserControl_Resize
End If
End Sub

Private Sub DestroyScrollBar()
Call DeActivateIPAO(Me)
If ScrollBarHandle <> 0 Then
    Call SubclassDetach(ScrollBarHandle, Me)
    ShowWindow ScrollBarHandle, SW_HIDE
    SetParent ScrollBarHandle, 0
    DestroyWindow ScrollBarHandle
    ScrollBarHandle = 0
End If
Call SubclassDetach(UserControl.hWnd, Me)
ScrollBarIsClick = False
ScrollBarMouseOver = False
ScrollBarTracking = False
ScrollBarScaled = False
ScrollBarWheelDelta = 0
ScrollBarHWheelDelta = 0
ScrollBarCharCodeCache = 0
End Sub

Private Function IWinSubclass_WndProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal dwRefData As Long, ByRef Handled As Boolean) As Long
Handled = True
Select Case dwRefData
    Case 1
        IWinSubclass_WndProc = WindowProcControl(hWnd, wMsg, wParam, lParam)
    Case 2
        IWinSubclass_WndProc = WindowProcUserControl(hWnd, wMsg, wParam, lParam)
End Select
End Function

Private Sub ApplyWheelScroll(ByVal hWnd As Long, ByVal Delta As Integer, ByRef Accumulator As Long, ByVal DirectionSign As Long)
If (Accumulator > 0 And Delta < 0) Or (Accumulator < 0 And Delta > 0) Then
    Accumulator = 0
End If
Accumulator = Accumulator + CLng(Delta)
Dim Steps As Long
Steps = Accumulator \ WHEEL_DELTA
If Steps = 0 Then Exit Sub
Accumulator = Accumulator - (Steps * WHEEL_DELTA)
Dim LineStep As Double
If PropWheelLines > 0 Then
    LineStep = CDbl(PropSmallChange) * CDbl(PropWheelLines)
Else
    Dim SysLines As Long
    SysLines = 3
    SystemParametersInfo SPI_GETWHEELSCROLLLINES, 0, SysLines, 0
    If SysLines = WHEEL_PAGESCROLL Then
        LineStep = CDbl(PropLargeChange)
    ElseIf SysLines <= 0 Then
        LineStep = 0#
    Else
        LineStep = CDbl(PropSmallChange) * CDbl(SysLines)
    End If
End If
If LineStep <= 0# Then Exit Sub
Dim NewVal As Long
NewVal = ClampValue(CDbl(PropValue) + CDbl(DirectionSign) * CDbl(Steps) * LineStep)
If NewVal <> PropValue Then
    PropValue = NewVal
    Call SyncScrollInfo(True)
    RaiseEvent Scroll
    If ScrollBarHandle <> hWnd Then Exit Sub
    UserControl.PropertyChanged "Value"
    On Error Resume Next
    UserControl.Extender.DataChanged = True
    On Error GoTo 0
    RaiseEvent Change
End If
End Sub

Private Function WindowProcControl(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Select Case wMsg
    Case WM_SETFOCUS
        If wParam <> UserControl.hWnd Then SetFocusAPI UserControl.hWnd: Exit Function
        Call ActivateIPAO(Me)
    Case WM_KILLFOCUS
        Call DeActivateIPAO(Me)
    Case WM_LBUTTONDOWN
        If GetFocus() <> hWnd Then SetFocusAPI UserControl.hWnd
        If ScrollBarHandle <> hWnd Then Exit Function
        ScrollBarIsClick = True
        RaiseEvent MouseDown(vbLeftButton, GetShiftStateFromParam(wParam), UserControl.ScaleX(Get_X_lParam(lParam), vbPixels, vbTwips), UserControl.ScaleY(Get_Y_lParam(lParam), vbPixels, vbTwips))
        If ScrollBarHandle <> hWnd Then Exit Function
    Case WM_MBUTTONDOWN, WM_RBUTTONDOWN
        If GetFocus() <> hWnd Then SetFocusAPI UserControl.hWnd
        If ScrollBarHandle <> hWnd Then Exit Function
    Case WM_SETCURSOR
        If LoWord(lParam) = HTCLIENT Then
            If MousePointerID(PropMousePointer) <> 0 Then
                Dim hCur As Long
                hCur = LoadCursor(0, MousePointerID(PropMousePointer))
                If hCur <> 0 Then
                    SetCursor hCur
                    WindowProcControl = 1
                    Exit Function
                End If
            ElseIf PropMousePointer = 99 Then
                If Not PropMouseIcon Is Nothing Then
                    If PropMouseIcon.Handle <> 0 Then
                        SetCursor PropMouseIcon.Handle
                        WindowProcControl = 1
                        Exit Function
                    End If
                End If
            End If
        End If
    Case WM_MOUSEWHEEL
        If PropMouseWheel = True And UserControl.Enabled = True Then
            Call ApplyWheelScroll(hWnd, HiWord(wParam), ScrollBarWheelDelta, -1)
            WindowProcControl = 0
            Exit Function
        End If
    Case WM_MOUSEHWHEEL
        If PropMouseWheel = True And UserControl.Enabled = True Then
            Call ApplyWheelScroll(hWnd, HiWord(wParam), ScrollBarHWheelDelta, 1)
            WindowProcControl = 0
            Exit Function
        End If
    Case WM_KEYDOWN, WM_KEYUP, WM_SYSKEYDOWN, WM_SYSKEYUP
        Dim KeyCode As Integer
        KeyCode = wParam And &HFF&
        If wMsg = WM_KEYDOWN Or wMsg = WM_KEYUP Then
            If wMsg = WM_KEYDOWN Then
                RaiseEvent KeyDown(KeyCode, GetShiftStateFromMsg())
            ElseIf wMsg = WM_KEYUP Then
                RaiseEvent KeyUp(KeyCode, GetShiftStateFromMsg())
            End If
            If ScrollBarHandle <> hWnd Then Exit Function
            ScrollBarCharCodeCache = ComCtlsPeekCharCode(hWnd)
        ElseIf wMsg = WM_SYSKEYDOWN Then
            RaiseEvent KeyDown(KeyCode, GetShiftStateFromMsg())
            If ScrollBarHandle <> hWnd Then Exit Function
        ElseIf wMsg = WM_SYSKEYUP Then
            RaiseEvent KeyUp(KeyCode, GetShiftStateFromMsg())
            If ScrollBarHandle <> hWnd Then Exit Function
        End If
        wParam = KeyCode
    Case WM_CHAR
        Dim KeyChar As Integer
        If ScrollBarCharCodeCache <> 0 Then
            KeyChar = CUIntToInt(ScrollBarCharCodeCache And &HFFFF&)
            ScrollBarCharCodeCache = 0
        Else
            KeyChar = CUIntToInt(wParam And &HFFFF&)
        End If
        RaiseEvent KeyPress(KeyChar)
        If ScrollBarHandle <> hWnd Then Exit Function
        wParam = CIntToUInt(KeyChar)
    Case WM_UNICHAR
        If wParam = UNICODE_NOCHAR Then
            WindowProcControl = 1
        Else
            Dim UTF16 As String
            UTF16 = UTF32CodePoint_To_UTF16(wParam)
            If Len(UTF16) = 1 Then
                SendMessage hWnd, WM_CHAR, CIntToUInt(AscW(UTF16)), ByVal lParam
            ElseIf Len(UTF16) = 2 Then
                SendMessage hWnd, WM_CHAR, CIntToUInt(AscW(Left$(UTF16, 1))), ByVal lParam
                If ScrollBarHandle <> hWnd Then Exit Function
                SendMessage hWnd, WM_CHAR, CIntToUInt(AscW(Right$(UTF16, 1))), ByVal lParam
            End If
            WindowProcControl = 0
        End If
        Exit Function
    Case WM_IME_CHAR
        SendMessage hWnd, WM_CHAR, wParam, ByVal lParam
        Exit Function
End Select
WindowProcControl = SubclassDefault(hWnd, wMsg, wParam, lParam)
If ScrollBarHandle <> hWnd Then Exit Function
Select Case wMsg
    Case WM_MBUTTONDOWN, WM_RBUTTONDOWN, WM_MOUSEMOVE, WM_LBUTTONUP, WM_MBUTTONUP, WM_RBUTTONUP
        Dim X As Single, Y As Single
        X = UserControl.ScaleX(Get_X_lParam(lParam), vbPixels, vbTwips)
        Y = UserControl.ScaleY(Get_Y_lParam(lParam), vbPixels, vbTwips)
        Select Case wMsg
            Case WM_MBUTTONDOWN
                ScrollBarIsClick = True
                RaiseEvent MouseDown(vbMiddleButton, GetShiftStateFromParam(wParam), X, Y)
            Case WM_RBUTTONDOWN
                ScrollBarIsClick = True
                RaiseEvent MouseDown(vbRightButton, GetShiftStateFromParam(wParam), X, Y)
            Case WM_MOUSEMOVE
                If ScrollBarMouseOver = False And PropMouseTrack = True Then
                    ScrollBarMouseOver = True
                    Call SubclassRequestMouseLeave(hWnd)
                    RaiseEvent MouseEnter
                    If ScrollBarHandle <> hWnd Then Exit Function
                End If
                RaiseEvent MouseMove(GetMouseStateFromParam(wParam), GetShiftStateFromParam(wParam), X, Y)
            Case WM_LBUTTONUP, WM_MBUTTONUP, WM_RBUTTONUP
                Select Case wMsg
                    Case WM_LBUTTONUP
                        RaiseEvent MouseUp(vbLeftButton, GetShiftStateFromParam(wParam), X, Y)
                    Case WM_MBUTTONUP
                        RaiseEvent MouseUp(vbMiddleButton, GetShiftStateFromParam(wParam), X, Y)
                    Case WM_RBUTTONUP
                        RaiseEvent MouseUp(vbRightButton, GetShiftStateFromParam(wParam), X, Y)
                End Select
                If ScrollBarHandle <> hWnd Then Exit Function
                If ScrollBarIsClick = True Then
                    ScrollBarIsClick = False
                    If (X >= 0 And X <= UserControl.Width) And (Y >= 0 And Y <= UserControl.Height) Then RaiseEvent Click
                End If
        End Select
    Case WM_LBUTTONDOWN
        ' DefWindowProc consumes WM_LBUTTONDOWN in a modal tracking loop without re-dispatching WM_LBUTTONUP.
        ScrollBarIsClick = False
    Case WM_MOUSELEAVE
        If ScrollBarMouseOver = True Then
            ScrollBarMouseOver = False
            RaiseEvent MouseLeave
        End If
End Select
End Function

Private Function WindowProcUserControl(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Select Case wMsg
    Case WM_SHOWWINDOW
        If wParam = 0 Then Call DeActivateIPAO(Me)
    Case WM_DESTROY
        Call DeActivateIPAO(Me)
    Case WM_HSCROLL, WM_VSCROLL
        If lParam = ScrollBarHandle And ScrollBarHandle <> 0 And UserControl.Enabled = True Then
            Dim SBCode As Long, NewVal As Long, OldVal As Long
            Dim WasTracking As Boolean, StartVal As Long, LiveChanged As Boolean
            SBCode = LoWord(wParam) And &HFFFF&
            Select Case SBCode
                Case SB_LINEUP
                    NewVal = ClampValue(CDbl(PropValue) - CDbl(PropSmallChange))
                Case SB_LINEDOWN
                    NewVal = ClampValue(CDbl(PropValue) + CDbl(PropSmallChange))
                Case SB_PAGEUP
                    NewVal = ClampValue(CDbl(PropValue) - CDbl(PropLargeChange))
                Case SB_PAGEDOWN
                    NewVal = ClampValue(CDbl(PropValue) + CDbl(PropLargeChange))
                Case SB_TOP
                    NewVal = PropMin
                Case SB_BOTTOM
                    NewVal = EffectiveMax()
                Case SB_THUMBTRACK
                    If ScrollBarTracking = False Then
                        ScrollBarTracking = True
                        ScrollBarTrackStartValue = PropValue
                    End If
                    NewVal = ReadTrackPos32(HiWord(wParam))
                    If PropLiveScroll = True Then
                        If NewVal <> PropValue Then
                            PropValue = NewVal
                            Call SyncScrollInfo(True)
                            RaiseEvent Scroll
                        End If
                    End If
                    WindowProcUserControl = 0
                    Exit Function
                Case SB_THUMBPOSITION
                    NewVal = ReadTrackPos32(HiWord(wParam))
                    WasTracking = ScrollBarTracking
                    If WasTracking = True Then StartVal = ScrollBarTrackStartValue Else StartVal = PropValue
                    ScrollBarTracking = False
                    LiveChanged = CBool(NewVal <> PropValue)
                    PropValue = NewVal
                    Call SyncScrollInfo(True)
                    If PropLiveScroll = False And LiveChanged = True Then
                        RaiseEvent Scroll
                        If ScrollBarHandle = 0 Then Exit Function
                    End If
                    If PropValue <> StartVal Or LiveChanged = True Then
                        UserControl.PropertyChanged "Value"
                        On Error Resume Next
                        UserControl.Extender.DataChanged = True
                        On Error GoTo 0
                        RaiseEvent Change
                    End If
                    WindowProcUserControl = 0
                    Exit Function
                Case SB_ENDSCROLL
                    If ScrollBarTracking = True Then
                        ScrollBarTracking = False
                        If PropLiveScroll = True And PropValue <> ScrollBarTrackStartValue Then
                            UserControl.PropertyChanged "Value"
                            On Error Resume Next
                            UserControl.Extender.DataChanged = True
                            On Error GoTo 0
                            RaiseEvent Change
                        ElseIf PropLiveScroll = False Then
                            Call SyncScrollInfo(True)
                        End If
                    End If
                    WindowProcUserControl = 0
                    Exit Function
                Case Else
                    WindowProcUserControl = SubclassDefault(hWnd, wMsg, wParam, lParam)
                    Exit Function
            End Select
            OldVal = PropValue
            If NewVal <> OldVal Then
                PropValue = NewVal
                Call SyncScrollInfo(True)
                UserControl.PropertyChanged "Value"
                On Error Resume Next
                UserControl.Extender.DataChanged = True
                On Error GoTo 0
                RaiseEvent Change
            End If
            WindowProcUserControl = 0
            Exit Function
        End If
    Case WM_CONTEXTMENU
        If wParam = ScrollBarHandle And ScrollBarHandle <> 0 Then
            Dim P2 As POINTAPI
            P2.X = Get_X_lParam(lParam)
            P2.Y = Get_Y_lParam(lParam)
            If P2.X = -1 And P2.Y = -1 Then
                RaiseEvent ContextMenu(-1, -1)
            Else
                ScreenToClient ScrollBarHandle, P2
                RaiseEvent ContextMenu(UserControl.ScaleX(P2.X, vbPixels, vbContainerPosition), UserControl.ScaleY(P2.Y, vbPixels, vbContainerPosition))
            End If
        End If
End Select
WindowProcUserControl = SubclassDefault(hWnd, wMsg, wParam, lParam)
If wMsg = WM_SETFOCUS Then
    If ScrollBarHandle <> 0 Then SetFocusAPI ScrollBarHandle
End If
End Function
