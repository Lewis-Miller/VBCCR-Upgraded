VERSION 5.00
Begin VB.UserControl ScrollViewport 
   Alignable       =   -1  'True
   AutoRedraw      =   0   'False
   BorderStyle     =   0  'None
   CanGetFocus     =   -1  'True
   ClientHeight    =   2400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3600
   ControlContainer=   -1  'True
   PropertyPages   =   "ScrollViewport.ctx":0000
   ScaleHeight     =   160
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   240
   ToolboxBitmap   =   "ScrollViewport.ctx":0040
End
Attribute VB_Name = "ScrollViewport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
#If False Then
Private SvpScrollBarsNone, SvpScrollBarsHorizontal, SvpScrollBarsVertical, SvpScrollBarsBoth, SvpScrollBarsAuto
#End If
Public Enum SvpScrollBarsConstants
    SvpScrollBarsNone = 0
    SvpScrollBarsHorizontal = 1
    SvpScrollBarsVertical = 2
    SvpScrollBarsBoth = 3
    SvpScrollBarsAuto = 4
End Enum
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
Private Type SCROLLINFO
    cbSize As Long
    fMask As Long
    nMin As Long
    nMax As Long
    nPage As Long
    nPos As Long
    nTrackPos As Long
End Type
Private Type NMHDR
    hWndFrom As Long
    IDFrom As Long
    Code As Long
End Type
Public Event Click()
Attribute Click.VB_Description = "Occurs when the user presses and then releases a mouse button over an object."
Attribute Click.VB_UserMemId = -600
Public Event DblClick()
Attribute DblClick.VB_Description = "Occurs when the user presses and then releases a mouse button and then presses and releases it again over an object."
Attribute DblClick.VB_UserMemId = -601
Public Event Scroll()
Attribute Scroll.VB_Description = "Occurs while a scroll box is being dragged or the viewport is scrolled via wheel input."
Public Event Change()
Attribute Change.VB_Description = "Occurs after the horizontal or vertical scroll position has changed."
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
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function PostMessage Lib "user32" Alias "PostMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function SetFocusAPI Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function IsChild Lib "user32" (ByVal hWndParent As Long, ByVal hWnd As Long) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function MapWindowPoints Lib "user32" (ByVal hWndFrom As Long, ByVal hWndTo As Long, ByRef lppt As Any, ByVal cPoints As Long) As Long
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As Long, ByRef lpPoint As POINTAPI) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, ByRef lpPoint As POINTAPI) As Long
Private Declare Function ShowScrollBar Lib "user32" (ByVal hWnd As Long, ByVal wBar As Long, ByVal bShow As Long) As Long
Private Declare Function EnableScrollBar Lib "user32" (ByVal hWnd As Long, ByVal wSBflags As Long, ByVal wArrows As Long) As Long
Private Declare Function SetScrollInfo Lib "user32" (ByVal hWnd As Long, ByVal fnBar As Long, ByRef lpsi As SCROLLINFO, ByVal fRedraw As Long) As Long
Private Declare Function GetScrollInfo Lib "user32" (ByVal hWnd As Long, ByVal fnBar As Long, ByRef lpsi As SCROLLINFO) As Long
Private Declare Function RedrawWindow Lib "user32" (ByVal hWnd As Long, ByVal lprcUpdate As Long, ByVal hrgnUpdate As Long, ByVal fuRedraw As Long) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoW" (ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As Any, ByVal fuWinIni As Long) As Long
Private Declare Function LoadCursor Lib "user32" Alias "LoadCursorW" (ByVal hInstance As Long, ByVal lpCursorName As Any) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private Const GWL_STYLE As Long = (-16)
Private Const WS_VISIBLE As Long = &H10000000
Private Const WS_VSCROLL As Long = &H200000
Private Const WS_HSCROLL As Long = &H100000
Private Const SB_HORZ As Long = 0
Private Const SB_VERT As Long = 1
Private Const SB_BOTH As Long = 3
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
Private Const SM_CXVSCROLL As Long = 2
Private Const SM_CYHSCROLL As Long = 3
Private Const RDW_INVALIDATE As Long = &H1
Private Const RDW_ERASE As Long = &H4
Private Const RDW_ALLCHILDREN As Long = &H80
Private Const RDW_UPDATENOW As Long = &H100
Private Const WM_USER As Long = &H400
Private Const UM_CHECKFOCUS As Long = (WM_USER + 101)
Private Const UM_RECALCCONTENT As Long = (WM_USER + 102)
Private Const WM_CREATE As Long = &H1
Private Const WM_DESTROY As Long = &H2
Private Const WM_SHOWWINDOW As Long = &H18
Private Const WM_PARENTNOTIFY As Long = &H210
Private Const WM_SETFOCUS As Long = &H7
Private Const WM_KILLFOCUS As Long = &H8
Private Const WM_SETCURSOR As Long = &H20, HTCLIENT As Long = 1
Private Const WM_MOUSEACTIVATE As Long = &H21
Private Const WM_NOTIFY As Long = &H4E
Private Const NM_SETFOCUS As Long = (-7)
Private Const WM_CONTEXTMENU As Long = &H7B
Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101
Private Const WM_CHAR As Long = &H102
Private Const WM_SYSKEYDOWN As Long = &H104
Private Const WM_SYSKEYUP As Long = &H105
Private Const WM_COMMAND As Long = &H111
Private Const EN_SETFOCUS As Long = &H100
Private Const CBN_SETFOCUS As Long = 3
Private Const LBN_SETFOCUS As Long = 4
Private Const BN_SETFOCUS As Long = 6
Private Const WM_TIMER As Long = &H113
Private Const TIMER_FOCUSWATCH As Long = 1
Private Const WM_HSCROLL As Long = &H114
Private Const WM_VSCROLL As Long = &H115
Private Const WM_MOUSEMOVE As Long = &H200
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202
Private Const WM_LBUTTONDBLCLK As Long = &H203
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_RBUTTONUP As Long = &H205
Private Const WM_MBUTTONDOWN As Long = &H207
Private Const WM_MBUTTONUP As Long = &H208
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WM_MOUSEHWHEEL As Long = &H20E
Private Const WM_MOUSELEAVE As Long = &H2A3
Private Const MK_SHIFT As Long = &H4
Private Const VK_CONTROL As Long = &H11
Private Const WHEEL_DELTA As Long = 120
Private Const WHEEL_PAGESCROLL As Long = (-1)
Private Const SPI_GETWHEELSCROLLLINES As Long = &H68
Implements IWinSubclass
Implements OLEGuids.IObjectSafety
Implements OLEGuids.IOleInPlaceActiveObjectVB
Implements OLEGuids.IPerPropertyBrowsingVB
Private ScrollViewportDesignMode As Boolean
Private ScrollViewportAttached As Boolean
Private ScrollViewportUpdating As Boolean
Private ScrollViewportRecalcing As Boolean
Private ScrollViewportMeasuredCount As Long
Private ScrollViewportMouseOver As Boolean
Private ScrollViewportTrackingH As Boolean
Private ScrollViewportTrackingV As Boolean
Private ScrollViewportTrackStartX As Long
Private ScrollViewportTrackStartY As Long
Private ScrollViewportWheelDelta As Long
Private ScrollViewportHWheelDelta As Long
Private ScrollViewportWheelLastVert As Boolean
Private ScrollViewportCharCodeCache As Long
Private ScrollViewportInitializing As Boolean
Private ScrollViewportShownOnce As Boolean
Private ScrollViewportInitX As Long
Private ScrollViewportInitY As Long
Private ScrollViewportLastFocusHWnd As Long
Private ScrollViewportFocusTimerActive As Boolean
Private DispIDMousePointer As Long
Private PropVisualStyles As Boolean
Private PropBorderStyle As CCBorderStyleConstants
Private PropMousePointer As Integer, PropMouseIcon As IPictureDisp
Private PropMouseTrack As Boolean
Private PropRightToLeft As Boolean
Private PropRightToLeftMode As CCRightToLeftModeConstants
Private PropScrollBars As SvpScrollBarsConstants
Private PropVirtualWidth As Long, PropVirtualHeight As Long
Private PropAutoSizeContent As Boolean
Private PropPaddingLeft As Long, PropPaddingTop As Long
Private PropPaddingRight As Long, PropPaddingBottom As Long
Private PropScrollX As Long, PropScrollY As Long
Private PropSmallChangeX As Long, PropSmallChangeY As Long
Private PropLargeChangeX As Long, PropLargeChangeY As Long
Private PropLiveScroll As Boolean
Private PropMouseWheel As Boolean
Private PropWheelLines As Long
Private PropAutoScrollIntoView As Boolean
Private PropKeyboardScroll As Boolean
Private PropDisableNoScroll As Boolean

Private Sub IObjectSafety_GetInterfaceSafetyOptions(ByRef riid As OLEGuids.OLECLSID, ByRef pdwSupportedOptions As Long, ByRef pdwEnabledOptions As Long)
Const INTERFACESAFE_FOR_UNTRUSTED_CALLER As Long = &H1, INTERFACESAFE_FOR_UNTRUSTED_DATA As Long = &H2
pdwSupportedOptions = INTERFACESAFE_FOR_UNTRUSTED_CALLER Or INTERFACESAFE_FOR_UNTRUSTED_DATA
pdwEnabledOptions = INTERFACESAFE_FOR_UNTRUSTED_CALLER Or INTERFACESAFE_FOR_UNTRUSTED_DATA
End Sub

Private Sub IObjectSafety_SetInterfaceSafetyOptions(ByRef riid As OLEGuids.OLECLSID, ByVal dwOptionsSetMask As Long, ByVal dwEnabledOptions As Long)
End Sub

Private Sub IOleInPlaceActiveObjectVB_TranslateAccelerator(ByRef Handled As Boolean, ByRef RetVal As Long, ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal Shift As Long)
If GetFocus() <> UserControl.hWnd Then Exit Sub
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
            If (PropKeyboardScroll = True And UserControl.Enabled = True) Or IsInputKey = True Then
                SendMessage UserControl.hWnd, wMsg, wParam, ByVal lParam
                Handled = True
            End If
        Case vbKeyTab, vbKeyReturn, vbKeyEscape
            If IsInputKey = True Then
                SendMessage UserControl.hWnd, wMsg, wParam, ByVal lParam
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
ScrollViewportInitializing = True
If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
On Error Resume Next
ScrollViewportDesignMode = Not Ambient.UserMode
On Error GoTo 0
UserControl.BackColor = vbButtonFace
PropVisualStyles = True
PropBorderStyle = CCBorderStyleSunken
PropMousePointer = 0: Set PropMouseIcon = Nothing
PropMouseTrack = False
PropRightToLeft = Ambient.RightToLeft
PropRightToLeftMode = CCRightToLeftModeVBAME
If PropRightToLeft = True Then Me.RightToLeft = True
PropScrollBars = SvpScrollBarsAuto
PropVirtualWidth = 0
PropVirtualHeight = 0
PropAutoSizeContent = False
PropPaddingLeft = 0
PropPaddingTop = 0
PropPaddingRight = 0
PropPaddingBottom = 0
PropScrollX = 0
PropScrollY = 0
PropSmallChangeX = 16
PropSmallChangeY = 16
PropLargeChangeX = 0
PropLargeChangeY = 0
PropLiveScroll = True
PropMouseWheel = True
PropWheelLines = 0
PropAutoScrollIntoView = True
PropKeyboardScroll = True
PropDisableNoScroll = False
ScrollViewportMeasuredCount = -1
ScrollViewportWheelLastVert = True
ScrollViewportShownOnce = False
ScrollViewportInitX = 0
ScrollViewportInitY = 0
Call InitViewportWindow
ScrollViewportInitializing = False
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
ScrollViewportInitializing = True
If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
On Error Resume Next
ScrollViewportDesignMode = Not Ambient.UserMode
On Error GoTo 0
With PropBag
    UserControl.BackColor = .ReadProperty("BackColor", vbButtonFace)
    Set UserControl.Picture = .ReadProperty("Picture", Nothing)
    PropVisualStyles = .ReadProperty("VisualStyles", True)
    PropBorderStyle = .ReadProperty("BorderStyle", CCBorderStyleSunken)
    If PropBorderStyle < CCBorderStyleNone Or PropBorderStyle > CCBorderStyleRaised Then PropBorderStyle = CCBorderStyleSunken
    UserControl.Enabled = .ReadProperty("Enabled", True)
    Dim InitDropMode As OLEDropModeConstants
    InitDropMode = .ReadProperty("OLEDropMode", OLEDropModeNone)
    If InitDropMode <> OLEDropModeNone And InitDropMode <> OLEDropModeManual Then InitDropMode = OLEDropModeNone
    UserControl.OLEDropMode = InitDropMode
    PropMousePointer = .ReadProperty("MousePointer", 0)
    Select Case PropMousePointer
        Case 0 To 16, 99
        Case Else
            PropMousePointer = 0
    End Select
    Set PropMouseIcon = .ReadProperty("MouseIcon", Nothing)
    PropMouseTrack = .ReadProperty("MouseTrack", False)
    PropRightToLeft = .ReadProperty("RightToLeft", False)
    PropRightToLeftMode = .ReadProperty("RightToLeftMode", CCRightToLeftModeVBAME)
    If PropRightToLeftMode < CCRightToLeftModeNoControl Or PropRightToLeftMode > CCRightToLeftModeOSLanguage Then PropRightToLeftMode = CCRightToLeftModeVBAME
    If PropRightToLeft = True Then Me.RightToLeft = True
    PropScrollBars = .ReadProperty("ScrollBars", SvpScrollBarsAuto)
    If PropScrollBars < SvpScrollBarsNone Or PropScrollBars > SvpScrollBarsAuto Then PropScrollBars = SvpScrollBarsAuto
    PropVirtualWidth = .ReadProperty("VirtualWidth", 0)
    If PropVirtualWidth < 0 Then PropVirtualWidth = 0
    PropVirtualHeight = .ReadProperty("VirtualHeight", 0)
    If PropVirtualHeight < 0 Then PropVirtualHeight = 0
    PropAutoSizeContent = .ReadProperty("AutoSizeContent", False)
    PropPaddingLeft = .ReadProperty("PaddingLeft", 0): If PropPaddingLeft < 0 Then PropPaddingLeft = 0
    PropPaddingTop = .ReadProperty("PaddingTop", 0): If PropPaddingTop < 0 Then PropPaddingTop = 0
    PropPaddingRight = .ReadProperty("PaddingRight", 0): If PropPaddingRight < 0 Then PropPaddingRight = 0
    PropPaddingBottom = .ReadProperty("PaddingBottom", 0): If PropPaddingBottom < 0 Then PropPaddingBottom = 0
    Dim InitX As Long, InitY As Long
    InitX = .ReadProperty("ScrollX", 0): If InitX < 0 Then InitX = 0
    InitY = .ReadProperty("ScrollY", 0): If InitY < 0 Then InitY = 0
    If ScrollViewportDesignMode = True Then
        PropScrollX = InitX
        PropScrollY = InitY
        ScrollViewportInitX = 0
        ScrollViewportInitY = 0
    Else
        PropScrollX = 0
        PropScrollY = 0
        ScrollViewportInitX = InitX
        ScrollViewportInitY = InitY
    End If
    PropSmallChangeX = .ReadProperty("SmallChangeX", 16): If PropSmallChangeX < 1 Then PropSmallChangeX = 16
    PropSmallChangeY = .ReadProperty("SmallChangeY", 16): If PropSmallChangeY < 1 Then PropSmallChangeY = 16
    PropLargeChangeX = .ReadProperty("LargeChangeX", 0): If PropLargeChangeX < 0 Then PropLargeChangeX = 0
    PropLargeChangeY = .ReadProperty("LargeChangeY", 0): If PropLargeChangeY < 0 Then PropLargeChangeY = 0
    PropLiveScroll = .ReadProperty("LiveScroll", True)
    PropMouseWheel = .ReadProperty("MouseWheel", True)
    PropWheelLines = .ReadProperty("WheelLines", 0): If PropWheelLines < 0 Then PropWheelLines = 0
    PropAutoScrollIntoView = .ReadProperty("AutoScrollIntoView", True)
    PropKeyboardScroll = .ReadProperty("KeyboardScroll", True)
    PropDisableNoScroll = .ReadProperty("DisableNoScroll", False)
End With
ScrollViewportMeasuredCount = -1
ScrollViewportWheelLastVert = True
ScrollViewportShownOnce = False
Call InitViewportWindow
ScrollViewportInitializing = False
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
With PropBag
    .WriteProperty "BackColor", UserControl.BackColor, vbButtonFace
    .WriteProperty "Picture", UserControl.Picture, Nothing
    .WriteProperty "VisualStyles", PropVisualStyles, True
    .WriteProperty "BorderStyle", PropBorderStyle, CCBorderStyleSunken
    .WriteProperty "Enabled", UserControl.Enabled, True
    .WriteProperty "OLEDropMode", UserControl.OLEDropMode, vbOLEDropNone
    .WriteProperty "MousePointer", PropMousePointer, 0
    .WriteProperty "MouseIcon", PropMouseIcon, Nothing
    .WriteProperty "MouseTrack", PropMouseTrack, False
    .WriteProperty "RightToLeft", PropRightToLeft, False
    .WriteProperty "RightToLeftMode", PropRightToLeftMode, CCRightToLeftModeVBAME
    .WriteProperty "ScrollBars", PropScrollBars, SvpScrollBarsAuto
    .WriteProperty "VirtualWidth", PropVirtualWidth, 0
    .WriteProperty "VirtualHeight", PropVirtualHeight, 0
    .WriteProperty "AutoSizeContent", PropAutoSizeContent, False
    .WriteProperty "PaddingLeft", PropPaddingLeft, 0
    .WriteProperty "PaddingTop", PropPaddingTop, 0
    .WriteProperty "PaddingRight", PropPaddingRight, 0
    .WriteProperty "PaddingBottom", PropPaddingBottom, 0
    .WriteProperty "ScrollX", PropScrollX, 0
    .WriteProperty "ScrollY", PropScrollY, 0
    .WriteProperty "SmallChangeX", PropSmallChangeX, 16
    .WriteProperty "SmallChangeY", PropSmallChangeY, 16
    .WriteProperty "LargeChangeX", PropLargeChangeX, 0
    .WriteProperty "LargeChangeY", PropLargeChangeY, 0
    .WriteProperty "LiveScroll", PropLiveScroll, True
    .WriteProperty "MouseWheel", PropMouseWheel, True
    .WriteProperty "WheelLines", PropWheelLines, 0
    .WriteProperty "AutoScrollIntoView", PropAutoScrollIntoView, True
    .WriteProperty "KeyboardScroll", PropKeyboardScroll, True
    .WriteProperty "DisableNoScroll", PropDisableNoScroll, False
End With
End Sub

Private Sub UserControl_Show()
If ScrollViewportDesignMode = False Then
    If PropAutoSizeContent = True Then
        Call RecalcContentSize
    Else
        Call UpdateScrollBars
    End If
    If ScrollViewportShownOnce = False Then
        ScrollViewportShownOnce = True
        If ScrollViewportInitX <> 0 Or ScrollViewportInitY <> 0 Then
            Dim InitX As Long, InitY As Long
            InitX = ScrollViewportInitX
            InitY = ScrollViewportInitY
            ScrollViewportInitX = 0
            ScrollViewportInitY = 0
            Call ApplyScrollPos(InitX, InitY, False, False, True)
        End If
    End If
Else
    Call UpdateScrollBars
End If
End Sub

Private Sub UserControl_Hide()
Call StopFocusTimer
ScrollViewportLastFocusHWnd = 0
Call DeActivateIPAO(Me)
End Sub

Private Sub UserControl_EnterFocus()
If ScrollViewportDesignMode = False And PropAutoScrollIntoView = True And UserControl.hWnd <> 0 Then
    Call StartFocusTimer
    PostMessage UserControl.hWnd, UM_CHECKFOCUS, 0, 0
End If
End Sub

Private Sub UserControl_ExitFocus()
Call StopFocusTimer
ScrollViewportLastFocusHWnd = 0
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
If ScrollViewportMouseOver = False And PropMouseTrack = True Then
    ScrollViewportMouseOver = True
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
If ScrollViewportUpdating = True Then Exit Sub
Static InProc As Boolean
If InProc = True Then Exit Sub
InProc = True
If DPICorrectionFactor() <> 1 Then Call SyncObjectRectsToContainer(Me)
If PropAutoSizeContent = True And ScrollViewportDesignMode = False Then
    Call RecalcContentSize
Else
    Call UpdateScrollBars
End If
InProc = False
End Sub

Private Sub UserControl_Terminate()
Call RemoveVTableHandling(Me, VTableInterfaceInPlaceActiveObject)
Call RemoveVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
Call DestroyScrollViewport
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

Public Sub ZOrder(Optional ByRef Position As Variant)
Attribute ZOrder.VB_Description = "Places a specified object at the front or back of the z-order within its graphical level."
If IsMissing(Position) Then Extender.ZOrder Else Extender.ZOrder Position
End Sub

Public Property Get Align() As Integer
Attribute Align.VB_Description = "Returns/sets a value that determines where an object is displayed on a form."
Attribute Align.VB_MemberFlags = "400"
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
Attribute Focused.VB_Description = "Returns True if the viewport or one of its child controls has keyboard focus."
If UserControl.hWnd <> 0 Then
    Dim hFocus As Long
    hFocus = GetFocus()
    If hFocus <> 0 Then Focused = CBool(hFocus = UserControl.hWnd Or IsChild(UserControl.hWnd, hFocus) <> 0)
End If
End Property

Public Sub Refresh()
Attribute Refresh.VB_Description = "Forces a complete repaint of a object."
Attribute Refresh.VB_UserMemId = -550
UserControl.Refresh
If UserControl.hWnd <> 0 Then RedrawWindow UserControl.hWnd, 0, 0, RDW_UPDATENOW Or RDW_INVALIDATE Or RDW_ERASE Or RDW_ALLCHILDREN
End Sub

Public Property Get hWnd() As Long
Attribute hWnd.VB_Description = "Returns a handle to a control."
Attribute hWnd.VB_UserMemId = -515
hWnd = UserControl.hWnd
End Property

Public Property Get hWndUserControl() As Long
Attribute hWndUserControl.VB_Description = "Returns a handle to a control."
hWndUserControl = UserControl.hWnd
End Property

Public Property Get ContainedControls() As VBRUN.ContainedControls
Attribute ContainedControls.VB_Description = "Returns a collection that allows access to the controls contained within the control that were added to the control by the developer who uses the control."
Set ContainedControls = UserControl.ContainedControls
End Property

Public Property Get BackColor() As OLE_COLOR
Attribute BackColor.VB_Description = "Returns/sets the background color used to display text and graphics in an object."
Attribute BackColor.VB_UserMemId = -501
BackColor = UserControl.BackColor
End Property

Public Property Let BackColor(ByVal Value As OLE_COLOR)
UserControl.BackColor = Value
UserControl.Refresh
UserControl.PropertyChanged "BackColor"
End Property

Public Property Get Picture() As IPictureDisp
Attribute Picture.VB_Description = "Returns/sets a graphic to be displayed in a control."
Set Picture = UserControl.Picture
End Property

Public Property Let Picture(ByVal Value As IPictureDisp)
Set Me.Picture = Value
End Property

Public Property Set Picture(ByVal Value As IPictureDisp)
Set UserControl.Picture = Value
UserControl.PropertyChanged "Picture"
End Property

Public Property Get VisualStyles() As Boolean
Attribute VisualStyles.VB_Description = "Returns/sets a value that determines whether the visual styles are enabled or not. Requires comctl32.dll version 6.0 or higher."
VisualStyles = PropVisualStyles
End Property

Public Property Let VisualStyles(ByVal Value As Boolean)
PropVisualStyles = Value
If UserControl.hWnd <> 0 Then
    If EnabledVisualStyles() = True Then
        If PropVisualStyles = True Then
            Call ActivateVisualStyles(UserControl.hWnd)
        Else
            Call RemoveVisualStyles(UserControl.hWnd)
        End If
        Call ComCtlsFrameChanged(UserControl.hWnd)
        Call UpdateScrollBars
    End If
End If
UserControl.PropertyChanged "VisualStyles"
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
If UserControl.hWnd <> 0 Then
    Call ComCtlsChangeBorderStyle(UserControl.hWnd, PropBorderStyle)
    Call UpdateScrollBars
End If
UserControl.PropertyChanged "BorderStyle"
End Property

Public Property Get Enabled() As Boolean
Attribute Enabled.VB_Description = "Returns/sets a value that determines whether an object can respond to user-generated events."
Attribute Enabled.VB_UserMemId = -514
Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
UserControl.Enabled = Value
If UserControl.hWnd <> 0 Then
    If Value = True Then
        EnableScrollBar UserControl.hWnd, SB_BOTH, ESB_ENABLE_BOTH
        Call UpdateScrollBars
    Else
        EnableScrollBar UserControl.hWnd, SB_BOTH, ESB_DISABLE_BOTH
    End If
End If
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
        If ScrollViewportDesignMode = True Then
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
Attribute MouseTrack.VB_Description = "Returns/sets whether mouse events occurs when the mouse pointer enters or leaves the control."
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
UserControl.PropertyChanged "RightToLeft"
End Property

Public Property Get RightToLeftMode() As CCRightToLeftModeConstants
Attribute RightToLeftMode.VB_Description = "Returns/sets the right-to-left mode."
RightToLeftMode = PropRightToLeftMode
End Property

Public Property Let RightToLeftMode(ByVal Value As CCRightToLeftModeConstants)
Select Case Value
    Case CCRightToLeftModeNoControl To CCRightToLeftModeOSLanguage
        PropRightToLeftMode = Value
    Case Else
        Err.Raise 380
End Select
Me.RightToLeft = PropRightToLeft
UserControl.PropertyChanged "RightToLeftMode"
End Property

Public Property Get ScrollBars() As SvpScrollBarsConstants
Attribute ScrollBars.VB_Description = "Returns/sets a value indicating whether horizontal or vertical scroll bars are displayed."
ScrollBars = PropScrollBars
End Property

Public Property Let ScrollBars(ByVal Value As SvpScrollBarsConstants)
Select Case Value
    Case SvpScrollBarsNone To SvpScrollBarsAuto
        PropScrollBars = Value
    Case Else
        Err.Raise 380
End Select
Call UpdateScrollBars
UserControl.PropertyChanged "ScrollBars"
End Property

Public Property Get VirtualWidth() As Long
Attribute VirtualWidth.VB_Description = "Returns/sets the virtual content width in pixels."
Call EnsureAutoSizeReady
VirtualWidth = PropVirtualWidth
End Property

Public Property Let VirtualWidth(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
If PropVirtualWidth <> Value Then
    PropVirtualWidth = Value
    Call UpdateScrollBars
End If
UserControl.PropertyChanged "VirtualWidth"
End Property

Public Property Get VirtualHeight() As Long
Attribute VirtualHeight.VB_Description = "Returns/sets the virtual content height in pixels."
Call EnsureAutoSizeReady
VirtualHeight = PropVirtualHeight
End Property

Public Property Let VirtualHeight(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
If PropVirtualHeight <> Value Then
    PropVirtualHeight = Value
    Call UpdateScrollBars
End If
UserControl.PropertyChanged "VirtualHeight"
End Property

Public Property Get AutoSizeContent() As Boolean
Attribute AutoSizeContent.VB_Description = "Returns/sets whether VirtualWidth and VirtualHeight automatically track the bounding box of contained controls."
AutoSizeContent = PropAutoSizeContent
End Property

Public Property Let AutoSizeContent(ByVal Value As Boolean)
PropAutoSizeContent = Value
If PropAutoSizeContent = True Then Call RecalcContentSize
UserControl.PropertyChanged "AutoSizeContent"
End Property

Public Property Get PaddingLeft() As Long
Attribute PaddingLeft.VB_Description = "Returns/sets the left padding margin in pixels used when calculating content size."
PaddingLeft = PropPaddingLeft
End Property

Public Property Let PaddingLeft(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
PropPaddingLeft = Value
If PropAutoSizeContent = True Then Call RecalcContentSize
UserControl.PropertyChanged "PaddingLeft"
End Property

Public Property Get PaddingTop() As Long
Attribute PaddingTop.VB_Description = "Returns/sets the top padding margin in pixels used when calculating content size."
PaddingTop = PropPaddingTop
End Property

Public Property Let PaddingTop(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
PropPaddingTop = Value
If PropAutoSizeContent = True Then Call RecalcContentSize
UserControl.PropertyChanged "PaddingTop"
End Property

Public Property Get PaddingRight() As Long
Attribute PaddingRight.VB_Description = "Returns/sets the right padding margin in pixels used when calculating content size."
PaddingRight = PropPaddingRight
End Property

Public Property Let PaddingRight(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
PropPaddingRight = Value
If PropAutoSizeContent = True Then Call RecalcContentSize
UserControl.PropertyChanged "PaddingRight"
End Property

Public Property Get PaddingBottom() As Long
Attribute PaddingBottom.VB_Description = "Returns/sets the bottom padding margin in pixels used when calculating content size."
PaddingBottom = PropPaddingBottom
End Property

Public Property Let PaddingBottom(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
PropPaddingBottom = Value
If PropAutoSizeContent = True Then Call RecalcContentSize
UserControl.PropertyChanged "PaddingBottom"
End Property

Public Property Get ScrollX() As Long
Attribute ScrollX.VB_Description = "Returns/sets the horizontal scroll position in pixels."
ScrollX = PropScrollX
End Property

Public Property Let ScrollX(ByVal Value As Long)
Call ApplyScrollPos(Value, PropScrollY, False, True, False)
End Property

Public Property Get ScrollY() As Long
Attribute ScrollY.VB_Description = "Returns/sets the vertical scroll position in pixels."
ScrollY = PropScrollY
End Property

Public Property Let ScrollY(ByVal Value As Long)
Call ApplyScrollPos(PropScrollX, Value, False, True, False)
End Property

Public Property Get MaxScrollX() As Long
Attribute MaxScrollX.VB_Description = "Returns the maximum valid horizontal scroll position in pixels."
Call EnsureAutoSizeReady
Dim CW As Long
CW = Me.ClientWidth
If PropVirtualWidth > CW Then MaxScrollX = PropVirtualWidth - CW Else MaxScrollX = 0
End Property

Public Property Get MaxScrollY() As Long
Attribute MaxScrollY.VB_Description = "Returns the maximum valid vertical scroll position in pixels."
Call EnsureAutoSizeReady
Dim CH As Long
CH = Me.ClientHeight
If PropVirtualHeight > CH Then MaxScrollY = PropVirtualHeight - CH Else MaxScrollY = 0
End Property

Public Property Get ClientWidth() As Long
Attribute ClientWidth.VB_Description = "Returns the current viewport client width in pixels."
Dim RC As RECT
If UserControl.hWnd <> 0 Then
    GetClientRect UserControl.hWnd, RC
    ClientWidth = RC.Right - RC.Left
    If ClientWidth < 0 Then ClientWidth = 0
End If
End Property

Public Property Get ClientHeight() As Long
Attribute ClientHeight.VB_Description = "Returns the current viewport client height in pixels."
Dim RC As RECT
If UserControl.hWnd <> 0 Then
    GetClientRect UserControl.hWnd, RC
    ClientHeight = RC.Bottom - RC.Top
    If ClientHeight < 0 Then ClientHeight = 0
End If
End Property

Public Property Get SmallChangeX() As Long
Attribute SmallChangeX.VB_Description = "Returns/sets the horizontal arrow-click step size in pixels."
SmallChangeX = PropSmallChangeX
End Property

Public Property Let SmallChangeX(ByVal Value As Long)
If Value < 1 Then Err.Raise 380
PropSmallChangeX = Value
UserControl.PropertyChanged "SmallChangeX"
End Property

Public Property Get SmallChangeY() As Long
Attribute SmallChangeY.VB_Description = "Returns/sets the vertical arrow-click step size in pixels."
SmallChangeY = PropSmallChangeY
End Property

Public Property Let SmallChangeY(ByVal Value As Long)
If Value < 1 Then Err.Raise 380
PropSmallChangeY = Value
UserControl.PropertyChanged "SmallChangeY"
End Property

Public Property Get LargeChangeX() As Long
Attribute LargeChangeX.VB_Description = "Returns/sets the horizontal page-click step size in pixels (0 uses viewport ClientWidth)."
LargeChangeX = PropLargeChangeX
End Property

Public Property Let LargeChangeX(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
PropLargeChangeX = Value
UserControl.PropertyChanged "LargeChangeX"
End Property

Public Property Get LargeChangeY() As Long
Attribute LargeChangeY.VB_Description = "Returns/sets the vertical page-click step size in pixels (0 uses viewport ClientHeight)."
LargeChangeY = PropLargeChangeY
End Property

Public Property Let LargeChangeY(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
PropLargeChangeY = Value
UserControl.PropertyChanged "LargeChangeY"
End Property

Public Property Get LiveScroll() As Boolean
Attribute LiveScroll.VB_Description = "Returns/sets whether contained controls and Scroll events update continuously while dragging a scrollbar thumb."
LiveScroll = PropLiveScroll
End Property

Public Property Let LiveScroll(ByVal Value As Boolean)
PropLiveScroll = Value
UserControl.PropertyChanged "LiveScroll"
End Property

Public Property Get MouseWheel() As Boolean
Attribute MouseWheel.VB_Description = "Returns/sets whether mouse wheel input scrolls the viewport."
MouseWheel = PropMouseWheel
End Property

Public Property Let MouseWheel(ByVal Value As Boolean)
PropMouseWheel = Value
UserControl.PropertyChanged "MouseWheel"
End Property

Public Property Get WheelLines() As Long
Attribute WheelLines.VB_Description = "Returns/sets how many SmallChange steps each mouse wheel notch scrolls (0 uses system setting)."
WheelLines = PropWheelLines
End Property

Public Property Let WheelLines(ByVal Value As Long)
If Value < 0 Then Err.Raise 380
PropWheelLines = Value
UserControl.PropertyChanged "WheelLines"
End Property

Public Property Get AutoScrollIntoView() As Boolean
Attribute AutoScrollIntoView.VB_Description = "Returns/sets whether receiving focus automatically scrolls a child control into the visible viewport."
AutoScrollIntoView = PropAutoScrollIntoView
End Property

Public Property Let AutoScrollIntoView(ByVal Value As Boolean)
PropAutoScrollIntoView = Value
If PropAutoScrollIntoView = False Then
    Call StopFocusTimer
    ScrollViewportLastFocusHWnd = 0
ElseIf ScrollViewportDesignMode = False And UserControl.hWnd <> 0 Then
    Dim hFocus As Long
    hFocus = GetFocus()
    If hFocus <> 0 And (hFocus = UserControl.hWnd Or IsChild(UserControl.hWnd, hFocus) <> 0) Then
        ScrollViewportLastFocusHWnd = hFocus
        Call StartFocusTimer
    End If
End If
UserControl.PropertyChanged "AutoScrollIntoView"
End Property

Public Property Get KeyboardScroll() As Boolean
Attribute KeyboardScroll.VB_Description = "Returns/sets whether arrow, PageUp/PageDown, and Home/End keys scroll when the viewport has focus."
KeyboardScroll = PropKeyboardScroll
End Property

Public Property Let KeyboardScroll(ByVal Value As Boolean)
PropKeyboardScroll = Value
UserControl.PropertyChanged "KeyboardScroll"
End Property

Public Property Get DisableNoScroll() As Boolean
Attribute DisableNoScroll.VB_Description = "Returns/sets whether forced scroll bars appear disabled rather than hidden when the virtual extent fits inside the viewport."
DisableNoScroll = PropDisableNoScroll
End Property

Public Property Let DisableNoScroll(ByVal Value As Boolean)
PropDisableNoScroll = Value
Call UpdateScrollBars
UserControl.PropertyChanged "DisableNoScroll"
End Property

Public Property Get ScrollXContainer() As Single
Attribute ScrollXContainer.VB_Description = "Returns/sets the horizontal scroll position in the parent container's ScaleMode units."
ScrollXContainer = UserControl.ScaleX(PropScrollX, vbPixels, vbContainerSize)
End Property

Public Property Let ScrollXContainer(ByVal Value As Single)
Me.ScrollX = ClampLongDbl(CDbl(UserControl.ScaleX(Value, vbContainerSize, vbPixels)), 0, Me.MaxScrollX)
End Property

Public Property Get ScrollYContainer() As Single
Attribute ScrollYContainer.VB_Description = "Returns/sets the vertical scroll position in the parent container's ScaleMode units."
ScrollYContainer = UserControl.ScaleY(PropScrollY, vbPixels, vbContainerSize)
End Property

Public Property Let ScrollYContainer(ByVal Value As Single)
Me.ScrollY = ClampLongDbl(CDbl(UserControl.ScaleY(Value, vbContainerSize, vbPixels)), 0, Me.MaxScrollY)
End Property

Public Property Get VirtualWidthContainer() As Single
Attribute VirtualWidthContainer.VB_Description = "Returns/sets the virtual width in the parent container's ScaleMode units."
Call EnsureAutoSizeReady
VirtualWidthContainer = UserControl.ScaleX(PropVirtualWidth, vbPixels, vbContainerSize)
End Property

Public Property Let VirtualWidthContainer(ByVal Value As Single)
If Value < 0! Then Err.Raise 380
Dim DblPx As Double
DblPx = CDbl(UserControl.ScaleX(Value, vbContainerSize, vbPixels))
If DblPx < 0# Or DblPx > 2147483647# Then Err.Raise 380
Me.VirtualWidth = CLng(DblPx)
End Property

Public Property Get VirtualHeightContainer() As Single
Attribute VirtualHeightContainer.VB_Description = "Returns/sets the virtual height in the parent container's ScaleMode units."
Call EnsureAutoSizeReady
VirtualHeightContainer = UserControl.ScaleY(PropVirtualHeight, vbPixels, vbContainerSize)
End Property

Public Property Let VirtualHeightContainer(ByVal Value As Single)
If Value < 0! Then Err.Raise 380
Dim DblPx As Double
DblPx = CDbl(UserControl.ScaleY(Value, vbContainerSize, vbPixels))
If DblPx < 0# Or DblPx > 2147483647# Then Err.Raise 380
Me.VirtualHeight = CLng(DblPx)
End Property

Public Sub SetVirtualSize(ByVal WidthPx As Long, ByVal HeightPx As Long)
Attribute SetVirtualSize.VB_Description = "Sets VirtualWidth and VirtualHeight in pixels in a single layout pass."
If WidthPx < 0 Or HeightPx < 0 Then Err.Raise 380
PropVirtualWidth = WidthPx
PropVirtualHeight = HeightPx
Call UpdateScrollBars
UserControl.PropertyChanged "VirtualWidth"
UserControl.PropertyChanged "VirtualHeight"
End Sub

Public Sub ScrollTo(ByVal X As Long, ByVal Y As Long)
Attribute ScrollTo.VB_Description = "Scrolls the viewport atomically to the specified horizontal and vertical pixel offsets."
Call EnsureAutoSizeReady
Call ApplyScrollPos(X, Y, False, True, False)
End Sub

Public Sub ScrollBy(ByVal DeltaX As Long, ByVal DeltaY As Long)
Attribute ScrollBy.VB_Description = "Scrolls the viewport relative to its current scroll position by DeltaX and DeltaY pixels."
Call EnsureAutoSizeReady
Dim TargetX As Long, TargetY As Long
TargetX = ClampLongDbl(CDbl(PropScrollX) + CDbl(DeltaX), 0, Me.MaxScrollX)
TargetY = ClampLongDbl(CDbl(PropScrollY) + CDbl(DeltaY), 0, Me.MaxScrollY)
Call ScrollTo(TargetX, TargetY)
End Sub

Public Sub ScrollToTop()
Attribute ScrollToTop.VB_Description = "Scrolls vertically to the top edge of the virtual area."
Me.ScrollY = 0
End Sub

Public Sub ScrollToBottom()
Attribute ScrollToBottom.VB_Description = "Scrolls vertically to the bottom edge of the virtual area."
Me.ScrollY = Me.MaxScrollY
End Sub

Public Sub ScrollToLeft()
Attribute ScrollToLeft.VB_Description = "Scrolls horizontally to the left edge of the virtual area."
Me.ScrollX = 0
End Sub

Public Sub ScrollToRight()
Attribute ScrollToRight.VB_Description = "Scrolls horizontally to the right edge of the virtual area."
Me.ScrollX = Me.MaxScrollX
End Sub

Private Sub EnsureAutoSizeReady()
If ScrollViewportDesignMode = False And PropAutoSizeContent = True Then
    If ScrollViewportRecalcing = False And ScrollViewportUpdating = False Then
        If UserControl.ContainedControls.Count <> ScrollViewportMeasuredCount Then
            Call RecalcContentSize
        End If
    End If
End If
End Sub

Public Sub RecalcContentSize()
Attribute RecalcContentSize.VB_Description = "Measures all visible contained controls plus Padding margins and updates VirtualWidth and VirtualHeight."
If ScrollViewportRecalcing = True Then Exit Sub
ScrollViewportRecalcing = True
ScrollViewportMeasuredCount = UserControl.ContainedControls.Count
Dim Ctrl As Object
Dim MaxW As Long, MaxH As Long
Dim MinW As Long, MinH As Long
Dim Vis As Boolean
Dim RTw As Single, BTw As Single
Dim RPx As Long, BPx As Long
Dim CurX As Long, CurY As Long
CurX = IIf(ScrollViewportDesignMode = False, PropScrollX, 0)
CurY = IIf(ScrollViewportDesignMode = False, PropScrollY, 0)
MinW = ClampLongDbl(CDbl(PropPaddingLeft) + CDbl(PropPaddingRight), 0, &H7FFFFFFF)
MinH = ClampLongDbl(CDbl(PropPaddingTop) + CDbl(PropPaddingBottom), 0, &H7FFFFFFF)
MaxW = MinW
MaxH = MinH
For Each Ctrl In UserControl.ContainedControls
    Vis = True
    Dim ChildHWnd As Long
    ChildHWnd = 0
    On Error Resume Next
    ChildHWnd = Ctrl.hWnd
    If Err.Number <> 0 Then
        ChildHWnd = 0
        Err.Clear
    End If
    If ChildHWnd <> 0 And IsWindow(ChildHWnd) <> 0 Then
        Vis = CBool((GetWindowLong(ChildHWnd, GWL_STYLE) And WS_VISIBLE) <> 0)
    Else
        Vis = Ctrl.Visible
        If Err.Number <> 0 Then
            Vis = True
            Err.Clear
        End If
    End If
    If Vis = True Then
        If TypeOf Ctrl Is VB.Line Then
            If Ctrl.X1 >= Ctrl.X2 Then RTw = Ctrl.X1 Else RTw = Ctrl.X2
            If Ctrl.Y1 >= Ctrl.Y2 Then BTw = Ctrl.Y1 Else BTw = Ctrl.Y2
        Else
            RTw = Ctrl.Left + Ctrl.Width
            BTw = Ctrl.Top + Ctrl.Height
        End If
        If Err.Number = 0 Then
            RPx = ClampLongDbl(CDbl(UserControl.ScaleX(RTw, vbTwips, vbPixels)) + CDbl(CurX) + CDbl(PropPaddingRight), 0, &H7FFFFFFF)
            BPx = ClampLongDbl(CDbl(UserControl.ScaleY(BTw, vbTwips, vbPixels)) + CDbl(CurY) + CDbl(PropPaddingBottom), 0, &H7FFFFFFF)
            If RPx > MaxW Then MaxW = RPx
            If BPx > MaxH Then MaxH = BPx
        Else
            Err.Clear
        End If
    End If
    On Error GoTo 0
Next Ctrl
If MaxW < 0 Then MaxW = 0
If MaxH < 0 Then MaxH = 0
PropVirtualWidth = MaxW
PropVirtualHeight = MaxH
ScrollViewportRecalcing = False
Call UpdateScrollBars
UserControl.PropertyChanged "VirtualWidth"
UserControl.PropertyChanged "VirtualHeight"
End Sub

Public Sub ScrollControlIntoView(ByVal Ctrl As Object, Optional ByVal Margin As Long = 8)
Attribute ScrollControlIntoView.VB_Description = "Scrolls the viewport just enough to make Ctrl (windowed, nested, or windowless) visible inside the client area."
If Ctrl Is Nothing Then Err.Raise 380
If UserControl.hWnd = 0 Then Exit Sub
Call EnsureAutoSizeReady
If Margin < 0 Then Margin = 0
Dim CtrlHWnd As Long
Dim RC As RECT
Dim HasRect As Boolean
On Error Resume Next
CtrlHWnd = Ctrl.hWnd
If Err.Number <> 0 Then
    CtrlHWnd = 0
    Err.Clear
End If
On Error GoTo 0
If CtrlHWnd <> 0 And IsWindow(CtrlHWnd) <> 0 Then
    If IsChild(UserControl.hWnd, CtrlHWnd) = 0 Then Exit Sub
    If GetWindowRect(CtrlHWnd, RC) <> 0 Then
        MapWindowPoints 0, UserControl.hWnd, RC, 2
        HasRect = True
    End If
End If
If HasRect = False Then
    Dim LTw As Single, TTw As Single, RTw As Single, BTw As Single
    Dim OffX As Long, OffY As Long
    Dim ContHWnd As Long
    Dim SrcScale As ScaleModeConstants
    SrcScale = vbTwips
    On Error Resume Next
    ContHWnd = Ctrl.Container.hWnd
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If
    If ContHWnd = 0 Then
        On Error GoTo 0
        Exit Sub
    End If
    If ContHWnd <> UserControl.hWnd Then
        If IsChild(UserControl.hWnd, ContHWnd) = 0 Then
            On Error GoTo 0
            Exit Sub
        End If
        Dim Pt As POINTAPI
        Pt.X = 0: Pt.Y = 0
        ClientToScreen ContHWnd, Pt
        MapWindowPoints 0, UserControl.hWnd, Pt, 1
        OffX = Pt.X
        OffY = Pt.Y
        Dim SMode As Long
        SMode = Ctrl.Container.ScaleMode
        If Err.Number = 0 And SMode >= vbTwips And SMode <= vbCentimeters Then
            SrcScale = SMode
        Else
            Err.Clear
        End If
    End If
    If TypeOf Ctrl Is VB.Line Then
        If Ctrl.X1 <= Ctrl.X2 Then LTw = Ctrl.X1: RTw = Ctrl.X2 Else LTw = Ctrl.X2: RTw = Ctrl.X1
        If Ctrl.Y1 <= Ctrl.Y2 Then TTw = Ctrl.Y1: BTw = Ctrl.Y2 Else TTw = Ctrl.Y2: BTw = Ctrl.Y1
    Else
        LTw = Ctrl.Left
        TTw = Ctrl.Top
        RTw = LTw + Ctrl.Width
        BTw = TTw + Ctrl.Height
    End If
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If
    On Error GoTo 0
    RC.Left = CLng(UserControl.ScaleX(LTw, SrcScale, vbPixels)) + OffX
    RC.Right = CLng(UserControl.ScaleX(RTw, SrcScale, vbPixels)) + OffX
    RC.Top = CLng(UserControl.ScaleY(TTw, SrcScale, vbPixels)) + OffY
    RC.Bottom = CLng(UserControl.ScaleY(BTw, SrcScale, vbPixels)) + OffY
End If
Call ScrollRectIntoView(RC, Margin)
End Sub

Private Sub ScrollHwndIntoView(ByVal TargetHWnd As Long)
If TargetHWnd = 0 Or UserControl.hWnd = 0 Then Exit Sub
If IsChild(UserControl.hWnd, TargetHWnd) = 0 Then Exit Sub
Dim RC As RECT
If GetWindowRect(TargetHWnd, RC) <> 0 Then
    MapWindowPoints 0, UserControl.hWnd, RC, 2
    Call ScrollRectIntoView(RC, 8)
End If
End Sub

Private Sub ScrollRectIntoView(ByRef RC As RECT, ByVal Margin As Long)
Dim ViewW As Long, ViewH As Long
Dim DeltaX As Long, DeltaY As Long
ViewW = Me.ClientWidth
ViewH = Me.ClientHeight
If ViewW > 0 Then
    If RC.Left - Margin < 0 Then
        DeltaX = RC.Left - Margin
    ElseIf RC.Right + Margin > ViewW Then
        DeltaX = (RC.Right + Margin) - ViewW
        If (RC.Left - DeltaX) < Margin Then
            DeltaX = RC.Left - Margin
        End If
    End If
End If
If ViewH > 0 Then
    If RC.Top - Margin < 0 Then
        DeltaY = RC.Top - Margin
    ElseIf RC.Bottom + Margin > ViewH Then
        DeltaY = (RC.Bottom + Margin) - ViewH
        If (RC.Top - DeltaY) < Margin Then
            DeltaY = RC.Top - Margin
        End If
    End If
End If
If DeltaX <> 0 Or DeltaY <> 0 Then Call ScrollBy(DeltaX, DeltaY)
End Sub

Private Sub InitViewportWindow()
If UserControl.hWnd = 0 Then Exit Sub
Call ComCtlsChangeBorderStyle(UserControl.hWnd, PropBorderStyle)
If EnabledVisualStyles() = True Then
    If PropVisualStyles = True Then
        Call ActivateVisualStyles(UserControl.hWnd)
    Else
        Call RemoveVisualStyles(UserControl.hWnd)
    End If
    Call ComCtlsFrameChanged(UserControl.hWnd)
End If
If ScrollViewportDesignMode = False And ScrollViewportAttached = False Then
    ScrollViewportAttached = SubclassAttach(UserControl.hWnd, Me, 1)
End If
Call UpdateScrollBars
If UserControl.Enabled = False Then EnableScrollBar UserControl.hWnd, SB_BOTH, ESB_DISABLE_BOTH
End Sub

Private Sub StartFocusTimer()
If UserControl.hWnd <> 0 And ScrollViewportDesignMode = False And PropAutoScrollIntoView = True Then
    If ScrollViewportFocusTimerActive = False Then
        If SetTimer(UserControl.hWnd, TIMER_FOCUSWATCH, 60, 0) <> 0 Then ScrollViewportFocusTimerActive = True
    End If
End If
End Sub

Private Sub StopFocusTimer()
If ScrollViewportFocusTimerActive = True Then
    If UserControl.hWnd <> 0 Then KillTimer UserControl.hWnd, TIMER_FOCUSWATCH
    ScrollViewportFocusTimerActive = False
End If
End Sub

Private Sub DestroyScrollViewport()
Call StopFocusTimer
Call DeActivateIPAO(Me)
If UserControl.hWnd <> 0 Then Call SubclassDetach(UserControl.hWnd, Me)
ScrollViewportAttached = False
ScrollViewportUpdating = False
ScrollViewportRecalcing = False
ScrollViewportMeasuredCount = -1
ScrollViewportMouseOver = False
ScrollViewportTrackingH = False
ScrollViewportTrackingV = False
ScrollViewportTrackStartX = 0
ScrollViewportTrackStartY = 0
ScrollViewportWheelDelta = 0
ScrollViewportHWheelDelta = 0
ScrollViewportWheelLastVert = True
ScrollViewportCharCodeCache = 0
ScrollViewportLastFocusHWnd = 0
ScrollViewportInitX = 0
ScrollViewportInitY = 0
ScrollViewportShownOnce = False
End Sub

Private Function ClampLongDbl(ByVal Value As Double, ByVal MinVal As Long, ByVal MaxVal As Long) As Long
If MaxVal < MinVal Then
    ClampLongDbl = MinVal
ElseIf Value <= CDbl(MinVal) Then
    ClampLongDbl = MinVal
ElseIf Value >= CDbl(MaxVal) Then
    ClampLongDbl = MaxVal
Else
    ClampLongDbl = CLng(Value)
End If
End Function

Private Function EffectiveLargeChangeX(ByVal ClientW As Long) As Long
If PropLargeChangeX > 0 Then
    EffectiveLargeChangeX = PropLargeChangeX
ElseIf ClientW > 0 Then
    EffectiveLargeChangeX = ClientW
Else
    EffectiveLargeChangeX = 1
End If
End Function

Private Function EffectiveLargeChangeY(ByVal ClientH As Long) As Long
If PropLargeChangeY > 0 Then
    EffectiveLargeChangeY = PropLargeChangeY
ElseIf ClientH > 0 Then
    EffectiveLargeChangeY = ClientH
Else
    EffectiveLargeChangeY = 1
End If
End Function

Private Sub UpdateScrollBars()
If UserControl.hWnd = 0 Or ScrollViewportUpdating = True Then Exit Sub
Call EnsureAutoSizeReady
ScrollViewportUpdating = True
Dim RC As RECT
Dim Style As Long
Dim VBarW As Long, HBarH As Long
Dim BaseW As Long, BaseH As Long
Dim ShowH As Boolean, ShowV As Boolean
Dim NeedH As Boolean, NeedV As Boolean
Dim ClientW As Long, ClientH As Long
Dim MaxX As Long, MaxY As Long
Dim OldX As Long, OldY As Long
Dim PosClamped As Boolean
GetClientRect UserControl.hWnd, RC
Style = GetWindowLong(UserControl.hWnd, GWL_STYLE)
VBarW = GetSystemMetrics(SM_CXVSCROLL)
HBarH = GetSystemMetrics(SM_CYHSCROLL)
BaseW = RC.Right - RC.Left
If (Style And WS_VSCROLL) <> 0 Then BaseW = BaseW + VBarW
BaseH = RC.Bottom - RC.Top
If (Style And WS_HSCROLL) <> 0 Then BaseH = BaseH + HBarH
If BaseW < 0 Then BaseW = 0
If BaseH < 0 Then BaseH = 0
Select Case PropScrollBars
    Case SvpScrollBarsNone
        ShowH = False: ShowV = False
    Case SvpScrollBarsHorizontal
        ShowH = CBool(ScrollViewportDesignMode = True Or PropDisableNoScroll = True Or PropVirtualWidth > BaseW)
        ShowV = False
    Case SvpScrollBarsVertical
        ShowH = False
        ShowV = CBool(ScrollViewportDesignMode = True Or PropDisableNoScroll = True Or PropVirtualHeight > BaseH)
    Case SvpScrollBarsBoth
        If ScrollViewportDesignMode = True Or PropDisableNoScroll = True Then
            ShowH = True: ShowV = True
        Else
            NeedH = (PropVirtualWidth > BaseW)
            NeedV = (PropVirtualHeight > BaseH)
            If NeedV = True And NeedH = False Then
                NeedH = (PropVirtualWidth > (BaseW - VBarW))
            End If
            If NeedH = True And NeedV = False Then
                NeedV = (PropVirtualHeight > (BaseH - HBarH))
            End If
            ShowH = NeedH
            ShowV = NeedV
        End If
    Case SvpScrollBarsAuto
        NeedH = (PropVirtualWidth > BaseW)
        NeedV = (PropVirtualHeight > BaseH)
        If NeedV = True And NeedH = False Then
            NeedH = (PropVirtualWidth > (BaseW - VBarW))
        End If
        If NeedH = True And NeedV = False Then
            NeedV = (PropVirtualHeight > (BaseH - HBarH))
        End If
        ShowH = NeedH
        ShowV = NeedV
End Select
ShowScrollBar UserControl.hWnd, SB_HORZ, IIf(ShowH, 1, 0)
ShowScrollBar UserControl.hWnd, SB_VERT, IIf(ShowV, 1, 0)
GetClientRect UserControl.hWnd, RC
ClientW = RC.Right - RC.Left: If ClientW < 0 Then ClientW = 0
ClientH = RC.Bottom - RC.Top: If ClientH < 0 Then ClientH = 0
If PropVirtualWidth > ClientW Then MaxX = PropVirtualWidth - ClientW Else MaxX = 0
If PropVirtualHeight > ClientH Then MaxY = PropVirtualHeight - ClientH Else MaxY = 0
OldX = PropScrollX
OldY = PropScrollY
PropScrollX = ClampLongDbl(CDbl(PropScrollX), 0, MaxX)
PropScrollY = ClampLongDbl(CDbl(PropScrollY), 0, MaxY)
PosClamped = CBool(PropScrollX <> OldX Or PropScrollY <> OldY)
If ScrollViewportDesignMode = False Then
    If PosClamped = True Then
        Call ShiftContainedControls(OldX - PropScrollX, OldY - PropScrollY)
    End If
End If
If ShowH = True Then
    Call ApplyScrollInfoBar(SB_HORZ, PropVirtualWidth, ClientW, PropScrollX, CBool(ScrollViewportDesignMode = True Or PropDisableNoScroll = True))
End If
If ShowV = True Then
    Call ApplyScrollInfoBar(SB_VERT, PropVirtualHeight, ClientH, PropScrollY, CBool(ScrollViewportDesignMode = True Or PropDisableNoScroll = True))
End If
If UserControl.Enabled = False Then EnableScrollBar UserControl.hWnd, SB_BOTH, ESB_DISABLE_BOTH
ScrollViewportUpdating = False
If PosClamped = True And ScrollViewportDesignMode = False And ScrollViewportInitializing = False Then
    If PropScrollX <> OldX Then UserControl.PropertyChanged "ScrollX"
    If PropScrollY <> OldY Then UserControl.PropertyChanged "ScrollY"
    RaiseEvent Change
End If
End Sub

Private Sub ApplyScrollInfoBar(ByVal fnBar As Long, ByVal VirtSize As Long, ByVal ClientSize As Long, ByVal PosVal As Long, ByVal ForceDisableNoScroll As Boolean)
Dim SI As SCROLLINFO
SI.cbSize = LenB(SI)
SI.fMask = SIF_RANGE Or SIF_PAGE Or SIF_POS
If ForceDisableNoScroll = True Then SI.fMask = SI.fMask Or SIF_DISABLENOSCROLL
If VirtSize > ClientSize And ClientSize > 0 Then
    SI.nMin = 0
    SI.nMax = VirtSize - 1
    SI.nPage = ClientSize
    SI.nPos = PosVal
Else
    SI.nMin = 0
    SI.nMax = 0
    SI.nPage = 0
    SI.nPos = 0
End If
SetScrollInfo UserControl.hWnd, fnBar, SI, 1
End Sub

Private Sub ShiftContainedControls(ByVal DeltaXPx As Long, ByVal DeltaYPx As Long)
If ScrollViewportDesignMode = True Then Exit Sub
If DeltaXPx = 0 And DeltaYPx = 0 Then Exit Sub
If UserControl.ContainedControls.Count = 0 Then Exit Sub
Dim dxTw As Single, dyTw As Single
dxTw = UserControl.ScaleX(DeltaXPx, vbPixels, vbTwips)
dyTw = UserControl.ScaleY(DeltaYPx, vbPixels, vbTwips)
Dim Ctrl As Object
For Each Ctrl In UserControl.ContainedControls
    On Error Resume Next
    If TypeOf Ctrl Is VB.Line Then
        Ctrl.X1 = Ctrl.X1 + dxTw
        Ctrl.X2 = Ctrl.X2 + dxTw
        Ctrl.Y1 = Ctrl.Y1 + dyTw
        Ctrl.Y2 = Ctrl.Y2 + dyTw
    Else
        Ctrl.Move Ctrl.Left + dxTw, Ctrl.Top + dyTw
        If Err.Number <> 0 Then
            Err.Clear
            Ctrl.Left = Ctrl.Left + dxTw
            Ctrl.Top = Ctrl.Top + dyTw
        End If
    End If
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
Next Ctrl
If UserControl.hWnd <> 0 And IsWindowVisible(UserControl.hWnd) <> 0 Then
    RedrawWindow UserControl.hWnd, 0, 0, RDW_INVALIDATE Or RDW_ERASE Or RDW_ALLCHILDREN Or RDW_UPDATENOW
End If
End Sub

Private Function ApplyScrollPos(ByVal TargetX As Long, ByVal TargetY As Long, ByVal RaiseScrollEvent As Boolean, ByVal RaiseChangeEvent As Boolean, Optional ByVal ForceSync As Boolean = False) As Boolean
ScrollViewportInitX = 0
ScrollViewportInitY = 0
Call EnsureAutoSizeReady
Dim NewX As Long, NewY As Long
Dim OldX As Long, OldY As Long
Dim CW As Long, CH As Long
CW = Me.ClientWidth
CH = Me.ClientHeight
NewX = ClampLongDbl(CDbl(TargetX), 0, Me.MaxScrollX)
NewY = ClampLongDbl(CDbl(TargetY), 0, Me.MaxScrollY)
OldX = PropScrollX
OldY = PropScrollY
If NewX = OldX And NewY = OldY And ForceSync = False Then Exit Function
PropScrollX = NewX
PropScrollY = NewY
If NewX <> OldX Or NewY <> OldY Then
    Call ShiftContainedControls(OldX - NewX, OldY - NewY)
End If
ScrollViewportUpdating = True
If (GetWindowLong(UserControl.hWnd, GWL_STYLE) And WS_HSCROLL) <> 0 Then
    Call ApplyScrollInfoBar(SB_HORZ, PropVirtualWidth, CW, PropScrollX, CBool(ScrollViewportDesignMode = True Or PropDisableNoScroll = True))
End If
If (GetWindowLong(UserControl.hWnd, GWL_STYLE) And WS_VSCROLL) <> 0 Then
    Call ApplyScrollInfoBar(SB_VERT, PropVirtualHeight, CH, PropScrollY, CBool(ScrollViewportDesignMode = True Or PropDisableNoScroll = True))
End If
If UserControl.Enabled = False Then EnableScrollBar UserControl.hWnd, SB_BOTH, ESB_DISABLE_BOTH
ScrollViewportUpdating = False
ApplyScrollPos = (NewX <> OldX Or NewY <> OldY)
If RaiseScrollEvent = True And ApplyScrollPos = True Then
    RaiseEvent Scroll
    If UserControl.hWnd = 0 Then Exit Function
End If
If RaiseChangeEvent = True And ApplyScrollPos = True Then
    If NewX <> OldX Then UserControl.PropertyChanged "ScrollX"
    If NewY <> OldY Then UserControl.PropertyChanged "ScrollY"
    RaiseEvent Change
End If
End Function

Private Function ReadTrackPos32(ByVal fnBar As Long, Optional ByVal FallbackWord As Integer = 0) As Long
Dim SI As SCROLLINFO
SI.cbSize = LenB(SI)
SI.fMask = SIF_TRACKPOS Or SIF_POS
If GetScrollInfo(UserControl.hWnd, fnBar, SI) <> 0 Then
    If SI.nTrackPos <> SI.nPos Then
        ReadTrackPos32 = SI.nTrackPos
    ElseIf (SI.nPos <= &HFFFF& Or FallbackWord <> 0) And (SI.nPos And &HFFFF&) <> CIntToUInt(FallbackWord) Then
        ReadTrackPos32 = CIntToUInt(FallbackWord)
    Else
        ReadTrackPos32 = SI.nTrackPos
    End If
Else
    ReadTrackPos32 = IIf(fnBar = SB_HORZ, PropScrollX, PropScrollY)
End If
End Function

Private Function IWinSubclass_WndProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal dwRefData As Long, ByRef Handled As Boolean) As Long
Select Case wMsg
    Case WM_PARENTNOTIFY
        If PropAutoSizeContent = True And ScrollViewportDesignMode = False Then
            Dim NotifyEvent As Long
            NotifyEvent = LoWord(wParam) And &HFFFF&
            If NotifyEvent = WM_CREATE Or NotifyEvent = WM_DESTROY Then
                ScrollViewportMeasuredCount = -1
                PostMessage UserControl.hWnd, UM_RECALCCONTENT, 0, 0
            End If
        End If
    Case UM_RECALCCONTENT
        Handled = True
        If PropAutoSizeContent = True And ScrollViewportDesignMode = False Then
            Call RecalcContentSize
        End If
        IWinSubclass_WndProc = 0
        Exit Function
    Case WM_DESTROY
        Call StopFocusTimer
        ScrollViewportLastFocusHWnd = 0
        Call DeActivateIPAO(Me)
    Case WM_SHOWWINDOW
        If wParam <> 0 Then
            If PropAutoSizeContent = True And ScrollViewportDesignMode = False Then
                Call RecalcContentSize
            End If
        Else
            Call StopFocusTimer
            ScrollViewportLastFocusHWnd = 0
            Call DeActivateIPAO(Me)
        End If
    Case WM_MOUSEACTIVATE
        If PropAutoScrollIntoView = True And ScrollViewportDesignMode = False Then
            PostMessage UserControl.hWnd, UM_CHECKFOCUS, 0, 0
        End If
    Case UM_CHECKFOCUS
        Handled = True
        If PropAutoScrollIntoView = True And ScrollViewportDesignMode = False Then
            Dim hFocus As Long
            hFocus = GetFocus()
            If hFocus <> 0 And IsChild(UserControl.hWnd, hFocus) <> 0 And hFocus <> ScrollViewportLastFocusHWnd Then
                ScrollViewportLastFocusHWnd = hFocus
                Call ScrollHwndIntoView(hFocus)
            End If
        End If
        IWinSubclass_WndProc = 0
        Exit Function
    Case WM_TIMER
        If wParam = TIMER_FOCUSWATCH Then
            Handled = True
            IWinSubclass_WndProc = 0
            Dim hCurFocus As Long
            hCurFocus = GetFocus()
            If hCurFocus = 0 Or (hCurFocus <> UserControl.hWnd And IsChild(UserControl.hWnd, hCurFocus) = 0) Then
                Call StopFocusTimer
                ScrollViewportLastFocusHWnd = 0
            ElseIf hCurFocus <> ScrollViewportLastFocusHWnd Then
                ScrollViewportLastFocusHWnd = hCurFocus
                If hCurFocus <> UserControl.hWnd And PropAutoScrollIntoView = True Then
                    Call ScrollHwndIntoView(hCurFocus)
                End If
            End If
            Exit Function
        End If
    Case WM_SETFOCUS
        Call ActivateIPAO(Me)
        ScrollViewportLastFocusHWnd = UserControl.hWnd
    Case WM_KILLFOCUS
        Call DeActivateIPAO(Me)
    Case WM_SETCURSOR
        If wParam = UserControl.hWnd And LoWord(lParam) = HTCLIENT Then
            If MousePointerID(PropMousePointer) <> 0 Then
                Dim hCur As Long
                hCur = LoadCursor(0, MousePointerID(PropMousePointer))
                If hCur <> 0 Then
                    SetCursor hCur
                    Handled = True
                    IWinSubclass_WndProc = 1
                    Exit Function
                End If
            ElseIf PropMousePointer = 99 Then
                If Not PropMouseIcon Is Nothing Then
                    If PropMouseIcon.Handle <> 0 Then
                        SetCursor PropMouseIcon.Handle
                        Handled = True
                        IWinSubclass_WndProc = 1
                        Exit Function
                    End If
                End If
            End If
        End If
    Case WM_HSCROLL, WM_VSCROLL
        If lParam = 0 Then
            Handled = True
            If UserControl.Enabled = True Then Call HandleScrollMessage(wMsg, wParam)
            IWinSubclass_WndProc = 0
            Exit Function
        End If
    Case WM_MOUSEWHEEL
        If PropMouseWheel = True And UserControl.Enabled = True Then
            Dim Keys As Long, VertMax As Long, HorzMax As Long, WantVert As Boolean
            Keys = LoWord(wParam) And &HFFFF&
            VertMax = Me.MaxScrollY
            HorzMax = Me.MaxScrollX
            If VertMax > 0 Or HorzMax > 0 Then
                WantVert = Not (((Keys And MK_SHIFT) <> 0 Or VertMax = 0) And HorzMax > 0)
                If WantVert <> ScrollViewportWheelLastVert Then
                    ScrollViewportWheelDelta = 0
                    ScrollViewportWheelLastVert = WantVert
                End If
                Handled = True
                If WantVert = False And HorzMax > 0 Then
                    Call ApplyWheelScroll(HiWord(wParam), ScrollViewportWheelDelta, False, -1)
                ElseIf VertMax > 0 Then
                    Call ApplyWheelScroll(HiWord(wParam), ScrollViewportWheelDelta, True, -1)
                End If
                IWinSubclass_WndProc = 0
                Exit Function
            End If
        End If
    Case WM_MOUSEHWHEEL
        If PropMouseWheel = True And UserControl.Enabled = True And Me.MaxScrollX > 0 Then
            Handled = True
            Call ApplyWheelScroll(HiWord(wParam), ScrollViewportHWheelDelta, False, 1)
            IWinSubclass_WndProc = 0
            Exit Function
        End If
    Case WM_COMMAND
        If PropAutoScrollIntoView = True And ScrollViewportDesignMode = False Then
            Dim NotifyCode As Long
            NotifyCode = HiWord(wParam) And &HFFFF&
            If NotifyCode = EN_SETFOCUS Or NotifyCode = CBN_SETFOCUS Or NotifyCode = LBN_SETFOCUS Or NotifyCode = BN_SETFOCUS Then
                If lParam <> 0 And IsChild(UserControl.hWnd, lParam) <> 0 Then
                    PostMessage UserControl.hWnd, UM_CHECKFOCUS, 0, 0
                End If
            End If
        End If
    Case WM_NOTIFY
        If lParam <> 0 And PropAutoScrollIntoView = True And ScrollViewportDesignMode = False Then
            Dim NM As NMHDR
            CopyMemory NM, ByVal lParam, LenB(NM)
            If NM.Code = NM_SETFOCUS And NM.hWndFrom <> 0 Then
                If IsChild(UserControl.hWnd, NM.hWndFrom) <> 0 Then
                    PostMessage UserControl.hWnd, UM_CHECKFOCUS, 0, 0
                End If
            End If
        End If
    Case WM_KEYDOWN, WM_KEYUP, WM_SYSKEYDOWN, WM_SYSKEYUP
        Dim KeyCode As Integer
        KeyCode = wParam And &HFF&
        If wMsg = WM_KEYDOWN Then
            RaiseEvent KeyDown(KeyCode, GetShiftStateFromMsg())
            If UserControl.hWnd <> hWnd Then Exit Function
            ScrollViewportCharCodeCache = ComCtlsPeekCharCode(hWnd)
            If PropKeyboardScroll = True And UserControl.Enabled = True And GetFocus() = UserControl.hWnd Then
                If HandleKeyScroll(KeyCode) = True Then
                    Handled = True
                    IWinSubclass_WndProc = 0
                    Exit Function
                End If
            End If
        ElseIf wMsg = WM_KEYUP Then
            RaiseEvent KeyUp(KeyCode, GetShiftStateFromMsg())
            If UserControl.hWnd <> hWnd Then Exit Function
            ScrollViewportCharCodeCache = ComCtlsPeekCharCode(hWnd)
        ElseIf wMsg = WM_SYSKEYDOWN Then
            RaiseEvent KeyDown(KeyCode, GetShiftStateFromMsg())
        ElseIf wMsg = WM_SYSKEYUP Then
            RaiseEvent KeyUp(KeyCode, GetShiftStateFromMsg())
        End If
    Case WM_CHAR
        Dim KeyChar As Integer
        If ScrollViewportCharCodeCache <> 0 Then
            KeyChar = CUIntToInt(ScrollViewportCharCodeCache And &HFFFF&)
            ScrollViewportCharCodeCache = 0
        Else
            KeyChar = CUIntToInt(wParam And &HFFFF&)
        End If
        RaiseEvent KeyPress(KeyChar)
    Case WM_CONTEXTMENU
        If wParam = UserControl.hWnd Then
            Dim P2 As POINTAPI
            P2.X = Get_X_lParam(lParam)
            P2.Y = Get_Y_lParam(lParam)
            If P2.X = -1 And P2.Y = -1 Then
                RaiseEvent ContextMenu(-1, -1)
            Else
                ScreenToClient UserControl.hWnd, P2
                RaiseEvent ContextMenu(UserControl.ScaleX(P2.X, vbPixels, vbContainerPosition), UserControl.ScaleY(P2.Y, vbPixels, vbContainerPosition))
            End If
            Handled = True
            IWinSubclass_WndProc = 0
            Exit Function
        End If
    Case WM_MOUSELEAVE
        If ScrollViewportMouseOver = True Then
            ScrollViewportMouseOver = False
            RaiseEvent MouseLeave
        End If
End Select
Handled = False
End Function

Private Sub HandleScrollMessage(ByVal wMsg As Long, ByVal wParam As Long)
Dim IsVert As Boolean
Dim fnBar As Long
Dim SBCode As Long
Dim ClientSz As Long, CurPos As Long, MaxPos As Long
Dim SmallStep As Long, LargeStep As Long, NewVal As Long
Dim WasTracking As Boolean, StartVal As Long, LiveChanged As Boolean
IsVert = (wMsg = WM_VSCROLL)
If IsVert = True Then
    fnBar = SB_VERT
    ClientSz = Me.ClientHeight
    CurPos = PropScrollY
    MaxPos = Me.MaxScrollY
    SmallStep = PropSmallChangeY
    LargeStep = EffectiveLargeChangeY(ClientSz)
Else
    fnBar = SB_HORZ
    ClientSz = Me.ClientWidth
    CurPos = PropScrollX
    MaxPos = Me.MaxScrollX
    SmallStep = PropSmallChangeX
    LargeStep = EffectiveLargeChangeX(ClientSz)
End If
SBCode = LoWord(wParam) And &HFFFF&
Select Case SBCode
    Case SB_LINEUP
        NewVal = ClampLongDbl(CDbl(CurPos) - CDbl(SmallStep), 0, MaxPos)
    Case SB_LINEDOWN
        NewVal = ClampLongDbl(CDbl(CurPos) + CDbl(SmallStep), 0, MaxPos)
    Case SB_PAGEUP
        NewVal = ClampLongDbl(CDbl(CurPos) - CDbl(LargeStep), 0, MaxPos)
    Case SB_PAGEDOWN
        NewVal = ClampLongDbl(CDbl(CurPos) + CDbl(LargeStep), 0, MaxPos)
    Case SB_TOP
        NewVal = 0
    Case SB_BOTTOM
        NewVal = MaxPos
    Case SB_THUMBTRACK
        If IsVert = True Then
            If ScrollViewportTrackingV = False Then
                ScrollViewportTrackingV = True
                ScrollViewportTrackStartY = PropScrollY
            End If
        Else
            If ScrollViewportTrackingH = False Then
                ScrollViewportTrackingH = True
                ScrollViewportTrackStartX = PropScrollX
            End If
        End If
        NewVal = ClampLongDbl(CDbl(ReadTrackPos32(fnBar, HiWord(wParam))), 0, MaxPos)
        If PropLiveScroll = True Then
            If IsVert = True Then
                Call ApplyScrollPos(PropScrollX, NewVal, True, False, False)
            Else
                Call ApplyScrollPos(NewVal, PropScrollY, True, False, False)
            End If
        End If
        Exit Sub
    Case SB_THUMBPOSITION
        NewVal = ClampLongDbl(CDbl(ReadTrackPos32(fnBar, HiWord(wParam))), 0, MaxPos)
        If IsVert = True Then
            WasTracking = ScrollViewportTrackingV
            If WasTracking = True Then StartVal = ScrollViewportTrackStartY Else StartVal = PropScrollY
            ScrollViewportTrackingV = False
            LiveChanged = CBool(NewVal <> PropScrollY)
            If LiveChanged = True Then
                Call ApplyScrollPos(PropScrollX, NewVal, CBool(Not PropLiveScroll), False, True)
            Else
                Call ApplyScrollPos(PropScrollX, NewVal, False, False, True)
            End If
            If UserControl.hWnd = 0 Then Exit Sub
            If PropScrollY <> StartVal Or LiveChanged = True Then
                UserControl.PropertyChanged "ScrollY"
                RaiseEvent Change
            End If
        Else
            WasTracking = ScrollViewportTrackingH
            If WasTracking = True Then StartVal = ScrollViewportTrackStartX Else StartVal = PropScrollX
            ScrollViewportTrackingH = False
            LiveChanged = CBool(NewVal <> PropScrollX)
            If LiveChanged = True Then
                Call ApplyScrollPos(NewVal, PropScrollY, CBool(Not PropLiveScroll), False, True)
            Else
                Call ApplyScrollPos(NewVal, PropScrollY, False, False, True)
            End If
            If UserControl.hWnd = 0 Then Exit Sub
            If PropScrollX <> StartVal Or LiveChanged = True Then
                UserControl.PropertyChanged "ScrollX"
                RaiseEvent Change
            End If
        End If
        Exit Sub
    Case SB_ENDSCROLL
        If IsVert = True Then
            If ScrollViewportTrackingV = True Then
                ScrollViewportTrackingV = False
                If PropLiveScroll = True Then
                    If PropScrollY <> ScrollViewportTrackStartY Then
                        UserControl.PropertyChanged "ScrollY"
                        RaiseEvent Change
                    End If
                Else
                    Call ApplyScrollPos(PropScrollX, PropScrollY, False, False, True)
                End If
            End If
        Else
            If ScrollViewportTrackingH = True Then
                ScrollViewportTrackingH = False
                If PropLiveScroll = True Then
                    If PropScrollX <> ScrollViewportTrackStartX Then
                        UserControl.PropertyChanged "ScrollX"
                        RaiseEvent Change
                    End If
                Else
                    Call ApplyScrollPos(PropScrollX, PropScrollY, False, False, True)
                End If
            End If
        End If
        Exit Sub
    Case Else
        Exit Sub
End Select
If NewVal <> CurPos Then
    If IsVert = True Then
        Call ApplyScrollPos(PropScrollX, NewVal, False, True, False)
    Else
        Call ApplyScrollPos(NewVal, PropScrollY, False, True, False)
    End If
End If
End Sub

Private Sub ApplyWheelScroll(ByVal Delta As Integer, ByRef Accumulator As Long, ByVal IsVert As Boolean, ByVal DirectionSign As Long)
If Delta = 0 Then Exit Sub
If (Accumulator > 0 And Delta < 0) Or (Accumulator < 0 And Delta > 0) Then Accumulator = 0
Accumulator = Accumulator + CLng(Delta)
Dim Steps As Long
Steps = Accumulator \ WHEEL_DELTA
If Steps = 0 Then Exit Sub
Accumulator = Accumulator - (Steps * WHEEL_DELTA)
Dim SmallStep As Long, LargeStep As Long, LineStep As Double
If IsVert = True Then
    SmallStep = PropSmallChangeY
    LargeStep = EffectiveLargeChangeY(Me.ClientHeight)
Else
    SmallStep = PropSmallChangeX
    LargeStep = EffectiveLargeChangeX(Me.ClientWidth)
End If
If PropWheelLines > 0 Then
    LineStep = CDbl(SmallStep) * CDbl(PropWheelLines)
Else
    Dim SysLines As Long
    SysLines = 3
    SystemParametersInfo SPI_GETWHEELSCROLLLINES, 0, SysLines, 0
    If SysLines = WHEEL_PAGESCROLL Then
        LineStep = CDbl(LargeStep)
    ElseIf SysLines <= 0 Then
        LineStep = 0#
    Else
        LineStep = CDbl(SmallStep) * CDbl(SysLines)
    End If
End If
If LineStep <= 0# Then Exit Sub
If IsVert = True Then
    Call ApplyScrollPos(PropScrollX, ClampLongDbl(CDbl(PropScrollY) + CDbl(DirectionSign) * CDbl(Steps) * LineStep, 0, Me.MaxScrollY), True, True, False)
Else
    Call ApplyScrollPos(ClampLongDbl(CDbl(PropScrollX) + CDbl(DirectionSign) * CDbl(Steps) * LineStep, 0, Me.MaxScrollX), PropScrollY, True, True, False)
End If
End Sub

Private Function HandleKeyScroll(ByVal KeyCode As Integer) As Boolean
Dim CtrlDown As Boolean
CtrlDown = CBool((GetKeyState(VK_CONTROL) And &H8000) <> 0)
Select Case KeyCode
    Case vbKeyUp
        Call ScrollBy(0, -PropSmallChangeY): HandleKeyScroll = True
    Case vbKeyDown
        Call ScrollBy(0, PropSmallChangeY): HandleKeyScroll = True
    Case vbKeyLeft
        Call ScrollBy(-PropSmallChangeX, 0): HandleKeyScroll = True
    Case vbKeyRight
        Call ScrollBy(PropSmallChangeX, 0): HandleKeyScroll = True
    Case vbKeyPageUp
        Call ScrollBy(0, -EffectiveLargeChangeY(Me.ClientHeight)): HandleKeyScroll = True
    Case vbKeyPageDown
        Call ScrollBy(0, EffectiveLargeChangeY(Me.ClientHeight)): HandleKeyScroll = True
    Case vbKeyHome
        If CtrlDown = True Then
            Call ScrollTo(0, 0)
        ElseIf Me.MaxScrollX > 0 Then
            Call ScrollToLeft
        Else
            Call ScrollToTop
        End If
        HandleKeyScroll = True
    Case vbKeyEnd
        If CtrlDown = True Then
            Call ScrollTo(Me.MaxScrollX, Me.MaxScrollY)
        ElseIf Me.MaxScrollX > 0 Then
            Call ScrollToRight
        Else
            Call ScrollToBottom
        End If
        HandleKeyScroll = True
End Select
End Function
