VERSION 5.00
Begin VB.UserControl ToggleSwitch 
   ClientHeight    =   360
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   DataBindingBehavior=   1  'vbSimpleBound
   HasDC           =   0   'False
   PropertyPages   =   "ToggleSwitch.ctx":0000
   ScaleHeight     =   24
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   160
   ToolboxBitmap   =   "ToggleSwitch.ctx":0037
End
Attribute VB_Name = "ToggleSwitch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

#If False Then
Private TglTextAfter, TglTextBefore, TglTextBeforeSplit, TglTextAfterSplit
Private TglStyleModern, TglStyleFilled
#End If

Public Enum TglTextPlacementConstants
    TglTextAfter = 0
    TglTextBefore = 1
    TglTextBeforeSplit = 2
    TglTextAfterSplit = 3
End Enum

Public Enum TglStyleConstants
    TglStyleModern = 0
    TglStyleFilled = 1
End Enum

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Type TACCEL
    FVirt As Byte
    Key As Integer
    Cmd As Integer
End Type

Private Type PAINTSTRUCT
    hDC As Long
    fErase As Long
    rcPaint As RECT
    fRestore As Long
    fIncUpdate As Long
    rgbReserved(0 To 31) As Byte
End Type

Private Type GdiplusStartupInput
    GdiplusVersion As Long
    DebugEventCallback As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

Public Event BeforeToggle(ByRef Cancel As Boolean)
Attribute BeforeToggle.VB_Description = "Occurs before the toggle state changes due to user interaction."
Public Event Click()
Attribute Click.VB_Description = "Occurs when the user presses and then releases a mouse button over an object."
Attribute Click.VB_UserMemId = -600
Public Event Change()
Attribute Change.VB_Description = "Occurs after the Value property has changed."
Public Event ContextMenu(ByVal X As Single, ByVal Y As Single)
Attribute ContextMenu.VB_Description = "Occurs when the user right-clicks the control or presses Shift+F10."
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
Attribute KeyPress.VB_Description = "Occurs when the user presses and releases an ANSI key."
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

Private Declare Function GdiplusStartup Lib "gdiplus" (ByRef Token As Long, ByRef InputBuf As GdiplusStartupInput, ByVal OutputBuf As Long) As Long
Private Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal Token As Long)
Private Declare Function GdipCreateFromHDC Lib "gdiplus" (ByVal hDC As Long, ByRef Graphics As Long) As Long
Private Declare Function GdipDeleteGraphics Lib "gdiplus" (ByVal Graphics As Long) As Long
Private Declare Function GdipSetSmoothingMode Lib "gdiplus" (ByVal Graphics As Long, ByVal SmoothingMd As Long) As Long
Private Declare Function GdipSetPixelOffsetMode Lib "gdiplus" (ByVal Graphics As Long, ByVal PixelOffsetMd As Long) As Long
Private Declare Function GdipCreateSolidFill Lib "gdiplus" (ByVal ARGB As Long, ByRef Brush As Long) As Long
Private Declare Function GdipDeleteBrush Lib "gdiplus" (ByVal Brush As Long) As Long
Private Declare Function GdipCreatePen1 Lib "gdiplus" (ByVal Color As Long, ByVal Width As Single, ByVal Unit As Long, ByRef Pen As Long) As Long
Private Declare Function GdipDeletePen Lib "gdiplus" (ByVal Pen As Long) As Long
Private Declare Function GdipCreatePath Lib "gdiplus" (ByVal BrushMode As Long, ByRef Path As Long) As Long
Private Declare Function GdipDeletePath Lib "gdiplus" (ByVal Path As Long) As Long
Private Declare Function GdipAddPathArc Lib "gdiplus" (ByVal Path As Long, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single, ByVal StartAngle As Single, ByVal SweepAngle As Single) As Long
Private Declare Function GdipClosePathFigure Lib "gdiplus" (ByVal Path As Long) As Long
Private Declare Function GdipFillPath Lib "gdiplus" (ByVal Graphics As Long, ByVal Brush As Long, ByVal Path As Long) As Long
Private Declare Function GdipDrawPath Lib "gdiplus" (ByVal Graphics As Long, ByVal Pen As Long, ByVal Path As Long) As Long
Private Declare Function GdipFillEllipse Lib "gdiplus" (ByVal Graphics As Long, ByVal Brush As Long, ByVal X As Single, ByVal Y As Single, ByVal Width As Single, ByVal Height As Single) As Long

Private Declare Function DrawThemeParentBackground Lib "uxtheme" (ByVal hWnd As Long, ByVal hDC As Long, ByRef pRect As RECT) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function InvalidateRect Lib "user32" (ByVal hWnd As Long, ByVal lpRect As Long, ByVal bErase As Long) As Long
Private Declare Function UpdateWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function BeginPaint Lib "user32" (ByVal hWnd As Long, ByRef lpPaint As PAINTSTRUCT) As Long
Private Declare Function EndPaint Lib "user32" (ByVal hWnd As Long, ByRef lpPaint As PAINTSTRUCT) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function MapWindowPoints Lib "user32" (ByVal hWndFrom As Long, ByVal hWndTo As Long, ByRef lpPoints As Any, ByVal cPoints As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function DrawText Lib "user32" Alias "DrawTextW" (ByVal hDC As Long, ByVal lpStr As Long, ByVal nCount As Long, ByRef lpRect As RECT, ByVal wFormat As Long) As Long
Private Declare Function SetFocusAPI Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal uIDEvent As Long) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function CreateAcceleratorTable Lib "user32" Alias "CreateAcceleratorTableW" (ByVal lpAccel As Long, ByVal cEntries As Long) As Long
Private Declare Function DestroyAcceleratorTable Lib "user32" (ByVal hAccel As Long) As Long
Private Declare Function VkKeyScan Lib "user32" Alias "VkKeyScanW" (ByVal cChar As Integer) As Integer
Private Declare Function LoadCursor Lib "user32" Alias "LoadCursorW" (ByVal hInstance As Long, ByVal lpCursorName As Any) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, ByRef lpPoint As POINTAPI) As Long

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function CreatePen Lib "gdi32" (ByVal nPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As Long
Private Declare Function RoundRect Lib "gdi32" (ByVal hDC As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal X3 As Long, ByVal Y3 As Long) As Long
Private Declare Function Ellipse Lib "gdi32" (ByVal hDC As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Function SetViewportOrgEx Lib "gdi32" (ByVal hDC As Long, ByVal nX As Long, ByVal nY As Long, ByRef lpPoint As POINTAPI) As Long
Private Declare Function SetBkMode Lib "gdi32" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long

Private Const HWND_DESKTOP As Long = &H0
Private Const SRCCOPY As Long = &HCC0020
Private Const PRF_CLIENT As Long = &H4&
Private Const TRANSPARENT_MODE As Long = 1&
Private Const PS_SOLID As Long = 0&

Private Const WM_DESTROY As Long = &H2
Private Const WM_SETFOCUS As Long = &H7
Private Const WM_KILLFOCUS As Long = &H8
Private Const WM_PAINT As Long = &HF
Private Const WM_ERASEBKGND As Long = &H14
Private Const WM_SHOWWINDOW As Long = &H18
Private Const WM_CANCELMODE As Long = &H1F
Private Const WM_SETCURSOR As Long = &H20
Private Const HTCLIENT As Long = 1&
Private Const WM_CONTEXTMENU As Long = &H7B
Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101
Private Const WM_SYSKEYDOWN As Long = &H104
Private Const WM_TIMER As Long = &H113
Private Const WM_UPDATEUISTATE As Long = &H128
Private Const WM_QUERYUISTATE As Long = &H129
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONDBLCLK As Long = &H203
Private Const WM_CAPTURECHANGED As Long = &H215
Private Const WM_MOUSELEAVE As Long = &H2A3
Private Const WM_MOVE As Long = &H3
Private Const WM_THEMECHANGED As Long = &H31A
Private Const WM_PRINTCLIENT As Long = &H318

Private Const UISF_HIDEFOCUS As Long = &H1&
Private Const UISF_HIDEACCEL As Long = &H2&
Private Const FALT As Long = &H10
Private Const FVIRTKEY As Long = &H1

Private Const DT_LEFT As Long = &H0&
Private Const DT_RIGHT As Long = &H2&
Private Const DT_VCENTER As Long = &H4&
Private Const DT_SINGLELINE As Long = &H20&
Private Const DT_NOCLIP As Long = &H100&
Private Const DT_CALCRECT As Long = &H400&
Private Const DT_NOPREFIX As Long = &H800&
Private Const DT_END_ELLIPSIS As Long = &H8000&
Private Const DT_RTLREADING As Long = &H20000
Private Const DT_HIDEPREFIX As Long = &H100000

Private Const SMOOTHING_MODE_ANTIALIAS As Long = 4&
Private Const PIXEL_OFFSET_MODE_HALF As Long = 4&
Private Const UNIT_PIXEL As Long = 2&
Private Const FILL_MODE_ALTERNATE As Long = 0&

Private Const TIMER_ID_ANIM As Long = 101&
Private Const ANIM_INTERVAL_MS As Long = 15&
Private Const ANIM_DURATION_MS As Long = 120&

Private Const DEFAULT_ON_COLOR As Long = &HC06700   ' RGB(0, 103, 192)
Private Const DEFAULT_OFF_COLOR As Long = &HCCCCCC  ' RGB(204, 204, 204)
Private Const DEFAULT_BORDER_COLOR As Long = &H767676 ' RGB(118, 118, 118)
Private Const DEFAULT_THUMB_COLOR As Long = &HFFFFFF ' RGB(255, 255, 255)
Private Const DEFAULT_OFFTHUMB_COLOR As Long = &H5C5C5C ' RGB(92, 92, 92)

Implements IWinSubclass
Implements OLEGuids.IObjectSafety
Implements OLEGuids.IOleInPlaceActiveObjectVB
Implements OLEGuids.IOleControlVB
Implements OLEGuids.IPerPropertyBrowsingVB

Private m_GdipToken As Long
Private m_Attached As Boolean
Private m_DesignMode As Boolean
Private m_InPaint As Boolean
Private m_FontHandle As Long
Private m_AccelHandle As Long
Private m_HasFocus As Boolean
Private m_Hovering As Boolean
Private m_MousePressed As Boolean
Private m_MouseInside As Boolean
Private m_KeyPressed As Boolean
Private m_KeyDownRepeat As Boolean
Private m_AnimActive As Boolean
Private m_AnimStartPos As Single
Private m_AnimTargetPos As Single
Private m_AnimPos As Single
Private m_AnimStartTick As Long

Private DispIDMousePointer As Long
Private DispIDTextPlacement As Long
Private DispIDStyle As Long

Private WithEvents PropFont As StdFont
Attribute PropFont.VB_VarHelpID = -1
Private PropValue As Boolean
Private PropCaption As String
Private PropOnCaption As String
Private PropOffCaption As String
Private PropTextPlacement As TglTextPlacementConstants
Private PropStyle As TglStyleConstants
Private PropAnimated As Boolean
Private PropOnColor As OLE_COLOR
Private PropOffColor As OLE_COLOR
Private PropBorderColor As OLE_COLOR
Private PropThumbColor As OLE_COLOR
Private PropOffThumbColor As OLE_COLOR
Private PropBackColor As OLE_COLOR
Private PropForeColor As OLE_COLOR
Private PropTransparent As Boolean
Private PropSwitchWidth As Long
Private PropSwitchHeight As Long
Private PropTextGap As Long
Private PropAutoSize As Boolean
Private PropDPIScale As Boolean
Private PropUseMnemonic As Boolean
Private PropLocked As Boolean
Private PropVisualStyles As Boolean
Private PropRightToLeft As Boolean
Private PropRightToLeftMode As CCRightToLeftModeConstants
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

Private Sub IOleInPlaceActiveObjectVB_TranslateAccelerator(ByRef Handled As Boolean, ByRef RetVal As Long, ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal Shift As Long)
If wMsg = WM_KEYDOWN Or wMsg = WM_KEYUP Then
    Dim KeyCode As Integer, IsInputKey As Boolean
    KeyCode = wParam And &HFF&
    If wMsg = WM_KEYDOWN Then
        RaiseEvent PreviewKeyDown(KeyCode, IsInputKey)
    ElseIf wMsg = WM_KEYUP Then
        RaiseEvent PreviewKeyUp(KeyCode, IsInputKey)
    End If
    If UserControl.hWnd = 0 Then Exit Sub
    Select Case KeyCode
        Case vbKeySpace, vbKeyLeft, vbKeyRight
            SendMessage UserControl.hWnd, wMsg, wParam, ByVal lParam
            Handled = True
        Case vbKeyUp, vbKeyDown, vbKeyPageDown, vbKeyPageUp, vbKeyHome, vbKeyEnd, vbKeyTab, vbKeyReturn, vbKeyEscape
            If IsInputKey = True Then
                SendMessage UserControl.hWnd, wMsg, wParam, ByVal lParam
                Handled = True
            End If
    End Select
End If
End Sub

Private Sub IOleControlVB_GetControlInfo(ByRef Handled As Boolean, ByRef AccelCount As Integer, ByRef AccelTable As Long, ByRef Flags As Long)
Static CmdID As Integer
If m_AccelHandle <> 0 Then
    DestroyAcceleratorTable m_AccelHandle
    m_AccelHandle = 0
End If
If UserControl.hWnd <> 0 And PropUseMnemonic = True Then
    Dim Accel As Integer, Vk As Integer, AccelArray() As TACCEL
    Accel = AccelCharCode(EffectiveCaption())
    If Accel <> 0 Then
        Vk = VkKeyScan(Accel)
        If Vk <> -1 Then
            ReDim AccelArray(0 To 0)
            With AccelArray(0)
                .FVirt = FALT Or FVIRTKEY
                If CmdID <= 0 Or CmdID >= 32000 Then CmdID = 1000 Else CmdID = CmdID + 100
                .Cmd = CmdID
                .Key = (Vk And &HFF&)
            End With
            m_AccelHandle = CreateAcceleratorTable(VarPtr(AccelArray(0)), 1&)
            If m_AccelHandle <> 0 Then
                AccelCount = 1
                AccelTable = m_AccelHandle
                Flags = 0
                Handled = True
            End If
        End If
    End If
End If
End Sub

Private Sub IOleControlVB_OnMnemonic(ByRef Handled As Boolean, ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal Shift As Long)
If UserControl.hWnd <> 0 And UserControl.Enabled = True And PropUseMnemonic = True And wMsg = WM_SYSKEYDOWN Then
    Dim Accel As Integer, Vk As Integer
    Accel = AccelCharCode(EffectiveCaption())
    If Accel <> 0 Then
        Vk = VkKeyScan(Accel)
        If Vk <> -1 Then
            If (Vk And &HFF&) = (wParam And &HFF&) Then
                SetFocusAPI UserControl.hWnd
                Call RequestUserToggle(-1&)
                Handled = True
            End If
        End If
    End If
End If
End Sub

Private Sub IPerPropertyBrowsingVB_GetDisplayString(ByRef Handled As Boolean, ByVal DispID As Long, ByRef DisplayName As String)
If DispID = DispIDMousePointer Then
    Call ComCtlsIPPBSetDisplayStringMousePointer(PropMousePointer, DisplayName)
    Handled = True
ElseIf DispID = DispIDTextPlacement Then
    Select Case PropTextPlacement
        Case TglTextAfter: DisplayName = "0 - TextAfter"
        Case TglTextBefore: DisplayName = "1 - TextBefore"
        Case TglTextBeforeSplit: DisplayName = "2 - TextBeforeSplit"
        Case TglTextAfterSplit: DisplayName = "3 - TextAfterSplit"
    End Select
    Handled = True
ElseIf DispID = DispIDStyle Then
    Select Case PropStyle
        Case TglStyleModern: DisplayName = "0 - Modern"
        Case TglStyleFilled: DisplayName = "1 - Filled"
    End Select
    Handled = True
End If
End Sub

Private Sub IPerPropertyBrowsingVB_GetPredefinedStrings(ByRef Handled As Boolean, ByVal DispID As Long, ByRef StringsOut() As String, ByRef CookiesOut() As Long)
If DispID = DispIDMousePointer Then
    Call ComCtlsIPPBSetPredefinedStringsMousePointer(StringsOut(), CookiesOut())
    Handled = True
ElseIf DispID = DispIDTextPlacement Then
    ReDim StringsOut(0 To 4) As String
    ReDim CookiesOut(0 To 4) As Long
    StringsOut(0) = "0 - TextAfter": CookiesOut(0) = TglTextAfter
    StringsOut(1) = "1 - TextBefore": CookiesOut(1) = TglTextBefore
    StringsOut(2) = "2 - TextBeforeSplit": CookiesOut(2) = TglTextBeforeSplit
    StringsOut(3) = "3 - TextAfterSplit": CookiesOut(3) = TglTextAfterSplit
    Handled = True
ElseIf DispID = DispIDStyle Then
    ReDim StringsOut(0 To 2) As String
    ReDim CookiesOut(0 To 2) As Long
    StringsOut(0) = "0 - Modern": CookiesOut(0) = TglStyleModern
    StringsOut(1) = "1 - Filled": CookiesOut(1) = TglStyleFilled
    Handled = True
End If
End Sub

Private Sub IPerPropertyBrowsingVB_GetPredefinedValue(ByRef Handled As Boolean, ByVal DispID As Long, ByVal Cookie As Long, ByRef Value As Variant)
If DispID = DispIDMousePointer Or DispID = DispIDTextPlacement Or DispID = DispIDStyle Then
    Value = Cookie
    Handled = True
End If
End Sub

Private Sub UserControl_Initialize()
Call EnsureGdipToken
Call SetVTableHandling(Me, VTableInterfaceInPlaceActiveObject)
Call SetVTableHandling(Me, VTableInterfaceControl)
Call SetVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
End Sub

Private Sub UserControl_InitProperties()
If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
If DispIDTextPlacement = 0 Then DispIDTextPlacement = GetDispID(Me, "TextPlacement")
If DispIDStyle = 0 Then DispIDStyle = GetDispID(Me, "Style")
On Error Resume Next
m_DesignMode = Not Ambient.UserMode
On Error GoTo 0
Set PropFont = CloneOLEFont(Ambient.Font)
PropValue = False
PropCaption = Ambient.DisplayName
PropOnCaption = vbNullString
PropOffCaption = vbNullString
PropTextPlacement = TglTextAfter
PropStyle = TglStyleModern
PropAnimated = True
PropOnColor = DEFAULT_ON_COLOR
PropOffColor = DEFAULT_OFF_COLOR
PropBorderColor = DEFAULT_BORDER_COLOR
PropThumbColor = DEFAULT_THUMB_COLOR
PropOffThumbColor = DEFAULT_OFFTHUMB_COLOR
PropBackColor = vbButtonFace
PropForeColor = vbButtonText
PropTransparent = False
PropSwitchWidth = 40&
PropSwitchHeight = 20&
PropTextGap = 8&
PropAutoSize = False
PropDPIScale = True
PropUseMnemonic = True
PropLocked = False
PropVisualStyles = True
PropRightToLeft = Ambient.RightToLeft
PropRightToLeftMode = CCRightToLeftModeVBAME
PropMousePointer = 0
Set PropMouseIcon = Nothing
PropMouseTrack = False
m_AnimPos = 0!
m_AnimTargetPos = 0!
Call InitControlWindow
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
If DispIDTextPlacement = 0 Then DispIDTextPlacement = GetDispID(Me, "TextPlacement")
If DispIDStyle = 0 Then DispIDStyle = GetDispID(Me, "Style")
On Error Resume Next
m_DesignMode = Not Ambient.UserMode
On Error GoTo 0
With PropBag
    Set PropFont = .ReadProperty("Font", Nothing)
    If PropFont Is Nothing Then Set PropFont = CloneOLEFont(Ambient.Font)
    PropValue = CBool(.ReadProperty("Value", False))
    PropCaption = VarToStr(.ReadProperty("Caption", Ambient.DisplayName))
    PropOnCaption = VarToStr(.ReadProperty("OnCaption", vbNullString))
    PropOffCaption = VarToStr(.ReadProperty("OffCaption", vbNullString))
    PropTextPlacement = ClampPlacement(.ReadProperty("TextPlacement", TglTextAfter))
    PropStyle = ClampStyle(.ReadProperty("Style", TglStyleModern))
    PropAnimated = CBool(.ReadProperty("Animated", True))
    PropOnColor = .ReadProperty("OnColor", DEFAULT_ON_COLOR)
    PropOffColor = .ReadProperty("OffColor", DEFAULT_OFF_COLOR)
    PropBorderColor = .ReadProperty("BorderColor", DEFAULT_BORDER_COLOR)
    PropThumbColor = .ReadProperty("ThumbColor", DEFAULT_THUMB_COLOR)
    PropOffThumbColor = .ReadProperty("OffThumbColor", DEFAULT_OFFTHUMB_COLOR)
    PropBackColor = .ReadProperty("BackColor", vbButtonFace)
    PropForeColor = .ReadProperty("ForeColor", vbButtonText)
    PropTransparent = CBool(.ReadProperty("Transparent", False))
    PropSwitchWidth = ClampRange(.ReadProperty("SwitchWidth", 40&), 20&, 200&)
    PropSwitchHeight = ClampRange(.ReadProperty("SwitchHeight", 20&), 12&, 100&)
    PropTextGap = ClampRange(.ReadProperty("TextGap", 8&), 0&, 100&)
    PropAutoSize = CBool(.ReadProperty("AutoSize", False))
    PropDPIScale = CBool(.ReadProperty("DPIScale", True))
    PropUseMnemonic = CBool(.ReadProperty("UseMnemonic", True))
    PropLocked = CBool(.ReadProperty("Locked", False))
    PropVisualStyles = CBool(.ReadProperty("VisualStyles", True))
    UserControl.Enabled = CBool(.ReadProperty("Enabled", True))
    Dim DropVal As Long
    DropVal = .ReadProperty("OLEDropMode", vbOLEDropNone)
    If DropVal = OLEDropModeNone Or DropVal = OLEDropModeManual Then
        UserControl.OLEDropMode = DropVal
    Else
        UserControl.OLEDropMode = vbOLEDropNone
    End If
    PropRightToLeft = CBool(.ReadProperty("RightToLeft", False))
    PropRightToLeftMode = .ReadProperty("RightToLeftMode", CCRightToLeftModeVBAME)
    Select Case PropRightToLeftMode
        Case CCRightToLeftModeNoControl, CCRightToLeftModeVBAME, CCRightToLeftModeSystemLocale, CCRightToLeftModeUserLocale, CCRightToLeftModeOSLanguage
        Case Else
            PropRightToLeftMode = CCRightToLeftModeVBAME
    End Select
    If PropRightToLeft = True Then Me.RightToLeft = True
    PropMousePointer = .ReadProperty("MousePointer", 0)
    Select Case PropMousePointer
        Case 0 To 16, 99
        Case Else
            PropMousePointer = 0
    End Select
    Set PropMouseIcon = .ReadProperty("MouseIcon", Nothing)
    PropMouseTrack = CBool(.ReadProperty("MouseTrack", False))
End With
m_AnimPos = IIf(PropValue, 1!, 0!)
m_AnimTargetPos = m_AnimPos
Call InitControlWindow
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
With PropBag
    .WriteProperty "Font", IIf(OLEFontIsEqual(PropFont, Ambient.Font) = False, PropFont, Nothing), Nothing
    .WriteProperty "Value", PropValue, False
    .WriteProperty "Caption", StrToVar(PropCaption), vbNullString
    .WriteProperty "OnCaption", StrToVar(PropOnCaption), vbNullString
    .WriteProperty "OffCaption", StrToVar(PropOffCaption), vbNullString
    .WriteProperty "TextPlacement", PropTextPlacement, TglTextAfter
    .WriteProperty "Style", PropStyle, TglStyleModern
    .WriteProperty "Animated", PropAnimated, True
    .WriteProperty "OnColor", PropOnColor, DEFAULT_ON_COLOR
    .WriteProperty "OffColor", PropOffColor, DEFAULT_OFF_COLOR
    .WriteProperty "BorderColor", PropBorderColor, DEFAULT_BORDER_COLOR
    .WriteProperty "ThumbColor", PropThumbColor, DEFAULT_THUMB_COLOR
    .WriteProperty "OffThumbColor", PropOffThumbColor, DEFAULT_OFFTHUMB_COLOR
    .WriteProperty "BackColor", PropBackColor, vbButtonFace
    .WriteProperty "ForeColor", PropForeColor, vbButtonText
    .WriteProperty "Transparent", PropTransparent, False
    .WriteProperty "SwitchWidth", PropSwitchWidth, 40&
    .WriteProperty "SwitchHeight", PropSwitchHeight, 20&
    .WriteProperty "TextGap", PropTextGap, 8&
    .WriteProperty "AutoSize", PropAutoSize, False
    .WriteProperty "DPIScale", PropDPIScale, True
    .WriteProperty "UseMnemonic", PropUseMnemonic, True
    .WriteProperty "Locked", PropLocked, False
    .WriteProperty "VisualStyles", PropVisualStyles, True
    .WriteProperty "Enabled", UserControl.Enabled, True
    .WriteProperty "OLEDropMode", UserControl.OLEDropMode, vbOLEDropNone
    .WriteProperty "RightToLeft", PropRightToLeft, False
    .WriteProperty "RightToLeftMode", PropRightToLeftMode, CCRightToLeftModeVBAME
    .WriteProperty "MousePointer", PropMousePointer, 0
    .WriteProperty "MouseIcon", PropMouseIcon, Nothing
    .WriteProperty "MouseTrack", PropMouseTrack, False
End With
End Sub

Private Sub UserControl_AmbientChanged(PropertyName As String)
If m_DesignMode = True And PropTransparent = True Then
    If PropertyName = "BackColor" Or PropertyName = vbNullString Then UserControl.Refresh
End If
End Sub

Private Sub UserControl_Show()
If m_DesignMode = True And PropTransparent = True Then UserControl.Refresh
End Sub

Private Sub UserControl_Paint()
If m_DesignMode = True Then
    Call PaintSurface(UserControl.hDC)
End If
End Sub

Private Sub UserControl_DblClick()
If UserControl.Enabled = True And PropLocked = False Then
    m_MousePressed = True
    m_MouseInside = True
    Call InvalidateView
End If
End Sub

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
RaiseEvent KeyDown(KeyCode, Shift)
If UserControl.hWnd = 0 Or KeyCode = 0 Then Exit Sub
If UserControl.Enabled = True And PropLocked = False Then
    Select Case KeyCode
        Case vbKeySpace
            If m_KeyDownRepeat = False And m_KeyPressed = False Then
                m_KeyPressed = True
                Call InvalidateView
            End If
        Case vbKeyLeft
            Call RequestUserToggle(IIf(PropRightToLeft, 1&, 0&))
        Case vbKeyRight
            Call RequestUserToggle(IIf(PropRightToLeft, 0&, 1&))
    End Select
End If
End Sub

Private Sub UserControl_KeyUp(KeyCode As Integer, Shift As Integer)
Dim OrigKey As Integer
OrigKey = KeyCode
RaiseEvent KeyUp(KeyCode, Shift)
If UserControl.hWnd = 0 Then Exit Sub
If OrigKey = vbKeySpace And m_KeyPressed = True Then
    m_KeyPressed = False
    Call InvalidateView
    If KeyCode <> 0 And UserControl.Enabled = True And PropLocked = False Then
        Call RequestUserToggle(-1&)
    End If
End If
End Sub

Private Sub UserControl_KeyPress(KeyAscii As Integer)
RaiseEvent KeyPress(KeyAscii)
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
If m_Hovering = False Then
    m_Hovering = True
    Call SubclassRequestMouseLeave(UserControl.hWnd)
    If PropMouseTrack = True Then
        RaiseEvent MouseEnter
        If UserControl.hWnd = 0 Then Exit Sub
    End If
End If
If Button = vbLeftButton And UserControl.Enabled = True And PropLocked = False Then
    m_MousePressed = True
    m_MouseInside = True
    Call InvalidateView
End If
RaiseEvent MouseDown(Button, Shift, UserControl.ScaleX(X, vbPixels, vbTwips), UserControl.ScaleY(Y, vbPixels, vbTwips))
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim NeedRedraw As Boolean
If m_Hovering = False Then
    m_Hovering = True
    Call SubclassRequestMouseLeave(UserControl.hWnd)
    NeedRedraw = True
    If PropMouseTrack = True Then
        RaiseEvent MouseEnter
        If UserControl.hWnd = 0 Then Exit Sub
    End If
End If
If m_MousePressed = True Then
    Dim NowInside As Boolean
    NowInside = CBool(X >= 0 And X < UserControl.ScaleWidth And Y >= 0 And Y < UserControl.ScaleHeight)
    If NowInside <> m_MouseInside Then
        m_MouseInside = NowInside
        NeedRedraw = True
    End If
End If
If NeedRedraw = True Then Call InvalidateView
RaiseEvent MouseMove(Button, Shift, UserControl.ScaleX(X, vbPixels, vbTwips), UserControl.ScaleY(Y, vbPixels, vbTwips))
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
Dim WasPressed As Boolean, WasInside As Boolean
If Button = vbLeftButton And m_MousePressed = True Then
    WasPressed = True
    WasInside = CBool(X >= 0 And X < UserControl.ScaleWidth And Y >= 0 And Y < UserControl.ScaleHeight)
    m_MousePressed = False
    m_MouseInside = False
    Call InvalidateView
End If
RaiseEvent MouseUp(Button, Shift, UserControl.ScaleX(X, vbPixels, vbTwips), UserControl.ScaleY(Y, vbPixels, vbTwips))
If WasPressed = True And WasInside = True And UserControl.hWnd <> 0 Then
    Call RequestUserToggle(-1&)
End If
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

Private Sub UserControl_Hide()
Call DeActivateIPAO(Me)
End Sub

Private Sub UserControl_Terminate()
Call DeActivateIPAO(Me)
Call RemoveVTableHandling(Me, VTableInterfaceInPlaceActiveObject)
Call RemoveVTableHandling(Me, VTableInterfaceControl)
Call RemoveVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
Call DestroyToggleSwitch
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

Public Sub SetFocus()
Attribute SetFocus.VB_Description = "Moves the focus to the specified object."
Extender.SetFocus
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

Public Property Get Value() As Boolean
Attribute Value.VB_Description = "Returns/sets the toggle state of the control."
Attribute Value.VB_UserMemId = 0
Attribute Value.VB_MemberFlags = "24"
Value = PropValue
End Property

Public Property Let Value(ByVal NewValue As Boolean)
If PropValue = NewValue Then Exit Property
If CanPropertyChange("Value") = False Then Exit Property
PropValue = NewValue
Call StopAnimationTimer
m_AnimPos = IIf(PropValue, 1!, 0!)
m_AnimTargetPos = m_AnimPos
UserControl.PropertyChanged "Value"
On Error Resume Next
UserControl.Extender.DataChanged = True
On Error GoTo 0
Call OnControlInfoChanged(Me)
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
RaiseEvent Change
End Property

Public Property Get Caption() As String
Attribute Caption.VB_Description = "Returns/sets the text displayed alongside the toggle switch."
Attribute Caption.VB_UserMemId = -518
Caption = PropCaption
End Property

Public Property Let Caption(ByVal NewValue As String)
If StrComp(PropCaption, NewValue, vbBinaryCompare) = 0 Then Exit Property
PropCaption = NewValue
UserControl.PropertyChanged "Caption"
Call OnControlInfoChanged(Me)
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Public Property Get OnCaption() As String
Attribute OnCaption.VB_Description = "Returns/sets an optional caption displayed when Value is True."
OnCaption = PropOnCaption
End Property

Public Property Let OnCaption(ByVal NewValue As String)
If StrComp(PropOnCaption, NewValue, vbBinaryCompare) = 0 Then Exit Property
PropOnCaption = NewValue
UserControl.PropertyChanged "OnCaption"
If PropValue = True Then
    Call OnControlInfoChanged(Me)
    If PropAutoSize = True Then Call ApplyAutoSize
    Call InvalidateView
End If
End Property

Public Property Get OffCaption() As String
Attribute OffCaption.VB_Description = "Returns/sets an optional caption displayed when Value is False."
OffCaption = PropOffCaption
End Property

Public Property Let OffCaption(ByVal NewValue As String)
If StrComp(PropOffCaption, NewValue, vbBinaryCompare) = 0 Then Exit Property
PropOffCaption = NewValue
UserControl.PropertyChanged "OffCaption"
If PropValue = False Then
    Call OnControlInfoChanged(Me)
    If PropAutoSize = True Then Call ApplyAutoSize
    Call InvalidateView
End If
End Property

Public Property Get TextPlacement() As TglTextPlacementConstants
Attribute TextPlacement.VB_Description = "Returns/sets how the caption and switch track are arranged."
TextPlacement = PropTextPlacement
End Property

Public Property Let TextPlacement(ByVal NewValue As TglTextPlacementConstants)
Select Case NewValue
    Case TglTextAfter, TglTextBefore, TglTextBeforeSplit, TglTextAfterSplit
        PropTextPlacement = NewValue
    Case Else
        Err.Raise 380
End Select
UserControl.PropertyChanged "TextPlacement"
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Public Property Get Style() As TglStyleConstants
Attribute Style.VB_Description = "Returns/sets the visual style of the toggle switch track and thumb."
Style = PropStyle
End Property

Public Property Let Style(ByVal NewValue As TglStyleConstants)
Select Case NewValue
    Case TglStyleModern, TglStyleFilled
        PropStyle = NewValue
    Case Else
        Err.Raise 380
End Select
UserControl.PropertyChanged "Style"
Call InvalidateView
End Property

Public Property Get Animated() As Boolean
Attribute Animated.VB_Description = "Returns/sets whether toggling smoothly animates the thumb at runtime."
Animated = PropAnimated
End Property

Public Property Let Animated(ByVal NewValue As Boolean)
PropAnimated = NewValue
If PropAnimated = False Then
    Call StopAnimationTimer
    m_AnimPos = IIf(PropValue, 1!, 0!)
    m_AnimTargetPos = m_AnimPos
End If
UserControl.PropertyChanged "Animated"
Call InvalidateView
End Property

Public Property Get OnColor() As OLE_COLOR
Attribute OnColor.VB_Description = "Returns/sets the track fill color when Value is True."
OnColor = PropOnColor
End Property

Public Property Let OnColor(ByVal NewValue As OLE_COLOR)
PropOnColor = NewValue
UserControl.PropertyChanged "OnColor"
Call InvalidateView
End Property

Public Property Get OffColor() As OLE_COLOR
Attribute OffColor.VB_Description = "Returns/sets the track color when Value is False."
OffColor = PropOffColor
End Property

Public Property Let OffColor(ByVal NewValue As OLE_COLOR)
PropOffColor = NewValue
UserControl.PropertyChanged "OffColor"
Call InvalidateView
End Property

Public Property Get BorderColor() As OLE_COLOR
Attribute BorderColor.VB_Description = "Returns/sets the track outline color when Style is Modern and Value is False."
BorderColor = PropBorderColor
End Property

Public Property Let BorderColor(ByVal NewValue As OLE_COLOR)
PropBorderColor = NewValue
UserControl.PropertyChanged "BorderColor"
Call InvalidateView
End Property

Public Property Get ThumbColor() As OLE_COLOR
Attribute ThumbColor.VB_Description = "Returns/sets the circular thumb color when Value is True (or both states in Filled style)."
ThumbColor = PropThumbColor
End Property

Public Property Let ThumbColor(ByVal NewValue As OLE_COLOR)
PropThumbColor = NewValue
UserControl.PropertyChanged "ThumbColor"
Call InvalidateView
End Property

Public Property Get OffThumbColor() As OLE_COLOR
Attribute OffThumbColor.VB_Description = "Returns/sets the circular thumb color when Style is Modern and Value is False."
OffThumbColor = PropOffThumbColor
End Property

Public Property Let OffThumbColor(ByVal NewValue As OLE_COLOR)
PropOffThumbColor = NewValue
UserControl.PropertyChanged "OffThumbColor"
Call InvalidateView
End Property

Public Property Get BackColor() As OLE_COLOR
Attribute BackColor.VB_Description = "Returns/sets the background color used behind the control when Transparent is False."
Attribute BackColor.VB_UserMemId = -501
BackColor = PropBackColor
End Property

Public Property Let BackColor(ByVal NewValue As OLE_COLOR)
PropBackColor = NewValue
UserControl.PropertyChanged "BackColor"
Call InvalidateView
End Property

Public Property Get ForeColor() As OLE_COLOR
Attribute ForeColor.VB_Description = "Returns/sets the foreground color used to draw the caption text."
Attribute ForeColor.VB_UserMemId = -513
ForeColor = PropForeColor
End Property

Public Property Let ForeColor(ByVal NewValue As OLE_COLOR)
PropForeColor = NewValue
UserControl.PropertyChanged "ForeColor"
Call InvalidateView
End Property

Public Property Get Font() As StdFont
Attribute Font.VB_Description = "Returns/sets the font used for the caption text."
Attribute Font.VB_UserMemId = -512
Set Font = PropFont
End Property

Public Property Let Font(ByVal NewValue As StdFont)
Set Me.Font = NewValue
End Property

Public Property Set Font(ByVal NewValue As StdFont)
If NewValue Is Nothing Then Set PropFont = CloneOLEFont(Ambient.Font) Else Set PropFont = CloneOLEFont(NewValue)
Call RebuildFontHandle
UserControl.PropertyChanged "Font"
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Private Sub PropFont_FontChanged(ByVal PropertyName As String)
Call RebuildFontHandle
UserControl.PropertyChanged "Font"
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Sub

Public Property Get Transparent() As Boolean
Attribute Transparent.VB_Description = "Returns/sets whether the control paints its parent background cleanly before drawing."
Transparent = PropTransparent
End Property

Public Property Let Transparent(ByVal NewValue As Boolean)
PropTransparent = NewValue
UserControl.PropertyChanged "Transparent"
Call InvalidateView
End Property

Public Property Get SwitchWidth() As Long
Attribute SwitchWidth.VB_Description = "Returns/sets the pill switch width in pixels (at 96 DPI when DPIScale is True)."
SwitchWidth = PropSwitchWidth
End Property

Public Property Let SwitchWidth(ByVal NewValue As Long)
If NewValue < 20 Or NewValue > 200 Then Err.Raise 380
PropSwitchWidth = NewValue
UserControl.PropertyChanged "SwitchWidth"
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Public Property Get SwitchHeight() As Long
Attribute SwitchHeight.VB_Description = "Returns/sets the pill switch height in pixels (at 96 DPI when DPIScale is True)."
SwitchHeight = PropSwitchHeight
End Property

Public Property Let SwitchHeight(ByVal NewValue As Long)
If NewValue < 12 Or NewValue > 100 Then Err.Raise 380
PropSwitchHeight = NewValue
UserControl.PropertyChanged "SwitchHeight"
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Public Property Get TextGap() As Long
Attribute TextGap.VB_Description = "Returns/sets the spacing between the switch track and caption text in pixels."
TextGap = PropTextGap
End Property

Public Property Let TextGap(ByVal NewValue As Long)
If NewValue < 0 Or NewValue > 100 Then Err.Raise 380
PropTextGap = NewValue
UserControl.PropertyChanged "TextGap"
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Public Property Get AutoSize() As Boolean
Attribute AutoSize.VB_Description = "Returns/sets whether the control automatically resizes to fit the switch and caption."
AutoSize = PropAutoSize
End Property

Public Property Let AutoSize(ByVal NewValue As Boolean)
PropAutoSize = NewValue
UserControl.PropertyChanged "AutoSize"
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Public Property Get DPIScale() As Boolean
Attribute DPIScale.VB_Description = "Returns/sets whether switch geometry and padding scale with system DPI."
DPIScale = PropDPIScale
End Property

Public Property Let DPIScale(ByVal NewValue As Boolean)
PropDPIScale = NewValue
UserControl.PropertyChanged "DPIScale"
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Public Property Get UseMnemonic() As Boolean
Attribute UseMnemonic.VB_Description = "Returns/sets whether an ampersand (&) in the caption defines an Alt+key mnemonic accelerator."
UseMnemonic = PropUseMnemonic
End Property

Public Property Let UseMnemonic(ByVal NewValue As Boolean)
PropUseMnemonic = NewValue
UserControl.PropertyChanged "UseMnemonic"
Call OnControlInfoChanged(Me)
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Property

Public Property Get Locked() As Boolean
Attribute Locked.VB_Description = "Returns/sets whether user interaction can change the Value property."
Locked = PropLocked
End Property

Public Property Let Locked(ByVal NewValue As Boolean)
PropLocked = NewValue
UserControl.PropertyChanged "Locked"
Call InvalidateView
End Property

Public Property Get Enabled() As Boolean
Attribute Enabled.VB_Description = "Returns/sets a value that determines whether the control can respond to user-generated events."
Attribute Enabled.VB_UserMemId = -514
Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal NewValue As Boolean)
UserControl.Enabled = NewValue
If NewValue = False Then
    m_MousePressed = False
    m_MouseInside = False
    m_KeyPressed = False
End If
UserControl.PropertyChanged "Enabled"
Call InvalidateView
End Property

Public Property Get VisualStyles() As Boolean
Attribute VisualStyles.VB_Description = "Returns/sets a value that determines whether visual styles are enabled for parent-background rendering."
VisualStyles = PropVisualStyles
End Property

Public Property Let VisualStyles(ByVal NewValue As Boolean)
PropVisualStyles = NewValue
UserControl.PropertyChanged "VisualStyles"
Call InvalidateView
End Property

Public Property Get RightToLeft() As Boolean
Attribute RightToLeft.VB_Description = "Determines text display direction and visual alignment on bidirectional systems."
Attribute RightToLeft.VB_UserMemId = -611
RightToLeft = PropRightToLeft
End Property

Public Property Let RightToLeft(ByVal NewValue As Boolean)
Call ComCtlsCheckRightToLeft(NewValue, UserControl.RightToLeft, PropRightToLeftMode)
PropRightToLeft = NewValue
UserControl.RightToLeft = PropRightToLeft
UserControl.PropertyChanged "RightToLeft"
Call InvalidateView
End Property

Public Property Get RightToLeftMode() As CCRightToLeftModeConstants
Attribute RightToLeftMode.VB_Description = "Returns/sets the right-to-left mode."
RightToLeftMode = PropRightToLeftMode
End Property

Public Property Let RightToLeftMode(ByVal NewValue As CCRightToLeftModeConstants)
Select Case NewValue
    Case CCRightToLeftModeNoControl, CCRightToLeftModeVBAME, CCRightToLeftModeSystemLocale, CCRightToLeftModeUserLocale, CCRightToLeftModeOSLanguage
        PropRightToLeftMode = NewValue
    Case Else
        Err.Raise 380
End Select
Me.RightToLeft = PropRightToLeft
UserControl.PropertyChanged "RightToLeftMode"
End Property

Public Property Get MousePointer() As Integer
Attribute MousePointer.VB_Description = "Returns/sets the type of mouse pointer displayed when over part of an object."
MousePointer = PropMousePointer
End Property

Public Property Let MousePointer(ByVal NewValue As Integer)
If NewValue < 0 Or NewValue > 16 Then
    If NewValue <> 99 Then Err.Raise 380
End If
PropMousePointer = NewValue
UserControl.PropertyChanged "MousePointer"
End Property

Public Property Get MouseIcon() As IPictureDisp
Attribute MouseIcon.VB_Description = "Returns/sets a custom mouse icon."
Set MouseIcon = PropMouseIcon
End Property

Public Property Let MouseIcon(ByVal NewValue As IPictureDisp)
Set Me.MouseIcon = NewValue
End Property

Public Property Set MouseIcon(ByVal NewValue As IPictureDisp)
If NewValue Is Nothing Then
    Set PropMouseIcon = Nothing
Else
    If NewValue.Type = vbPicTypeIcon Or NewValue.Handle = 0 Then
        Set PropMouseIcon = NewValue
    Else
        If m_DesignMode = True Then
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
Attribute MouseTrack.VB_Description = "Returns/sets whether mouse enter and leave events are fired."
MouseTrack = PropMouseTrack
End Property

Public Property Let MouseTrack(ByVal NewValue As Boolean)
PropMouseTrack = NewValue
UserControl.PropertyChanged "MouseTrack"
End Property

Public Property Get OLEDropMode() As OLEDropModeConstants
Attribute OLEDropMode.VB_Description = "Returns/sets whether this object can act as an OLE drop target."
OLEDropMode = UserControl.OLEDropMode
End Property

Public Property Let OLEDropMode(ByVal NewValue As OLEDropModeConstants)
Select Case NewValue
    Case vbOLEDropNone, vbOLEDropManual
        UserControl.OLEDropMode = NewValue
    Case Else
        Err.Raise 380
End Select
UserControl.PropertyChanged "OLEDropMode"
End Property

Public Property Get Focused() As Boolean
Attribute Focused.VB_Description = "Returns True if the control currently has keyboard focus."
Focused = CBool(UserControl.hWnd <> 0 And GetFocus() = UserControl.hWnd)
End Property

Public Sub Refresh()
Attribute Refresh.VB_Description = "Forces a complete repaint of a object."
Attribute Refresh.VB_UserMemId = -550
If UserControl.hWnd <> 0 Then
    InvalidateRect UserControl.hWnd, 0&, 0&
    UpdateWindow UserControl.hWnd
Else
    UserControl.Refresh
End If
End Sub

Public Sub Toggle()
Attribute Toggle.VB_Description = "Toggles the Value property through the standard user-interaction flow (including BeforeToggle, Change, and Click)."
Call RequestUserToggle(-1&)
End Sub

Private Function ClampPlacement(ByVal ValIn As Long) As TglTextPlacementConstants
If ValIn < TglTextAfter Or ValIn > TglTextAfterSplit Then
    ClampPlacement = TglTextAfter
Else
    ClampPlacement = ValIn
End If
End Function

Private Function ClampStyle(ByVal ValIn As Long) As TglStyleConstants
If ValIn < TglStyleModern Or ValIn > TglStyleFilled Then
    ClampStyle = TglStyleModern
Else
    ClampStyle = ValIn
End If
End Function

Private Function ClampRange(ByVal ValIn As Long, ByVal MinVal As Long, ByVal MaxVal As Long) As Long
If ValIn < MinVal Then
    ClampRange = MinVal
ElseIf ValIn > MaxVal Then
    ClampRange = MaxVal
Else
    ClampRange = ValIn
End If
End Function

Private Function EnsureGdipToken() As Boolean
If m_GdipToken = 0 Then
    Dim tSI As GdiplusStartupInput
    tSI.GdiplusVersion = 1
    If GdiplusStartup(m_GdipToken, tSI, 0&) <> 0 Then
        m_GdipToken = 0
        Exit Function
    End If
End If
EnsureGdipToken = True
End Function

Private Sub InitControlWindow()
Call EnsureGdipToken
Call RebuildFontHandle
If m_DesignMode = False And UserControl.hWnd <> 0 And m_Attached = False Then
    m_Attached = SubclassAttach(UserControl.hWnd, Me, 0&)
End If
Call OnControlInfoChanged(Me)
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
End Sub

Private Sub DestroyToggleSwitch()
Call StopAnimationTimer
If m_AccelHandle <> 0 Then
    DestroyAcceleratorTable m_AccelHandle
    m_AccelHandle = 0
End If
If m_FontHandle <> 0 Then
    DeleteObject m_FontHandle
    m_FontHandle = 0
End If
If UserControl.hWnd <> 0 Then
    Call SubclassDetach(UserControl.hWnd, Me)
End If
m_Attached = False
m_InPaint = False
m_Hovering = False
m_MousePressed = False
m_MouseInside = False
m_KeyPressed = False
m_KeyDownRepeat = False
m_HasFocus = False
If m_GdipToken <> 0 Then
    GdiplusShutdown m_GdipToken
    m_GdipToken = 0
End If
End Sub

Private Sub RebuildFontHandle()
If m_FontHandle <> 0 Then
    DeleteObject m_FontHandle
    m_FontHandle = 0
End If
If Not PropFont Is Nothing Then
    m_FontHandle = CreateGDIFontFromOLEFont(PropFont)
End If
End Sub

Private Function EffectiveCaption() As String
If PropValue = True Then
    If Len(PropOnCaption) > 0 Then
        EffectiveCaption = PropOnCaption
        Exit Function
    End If
Else
    If Len(PropOffCaption) > 0 Then
        EffectiveCaption = PropOffCaption
        Exit Function
    End If
End If
EffectiveCaption = PropCaption
End Function

Private Function GetScaleXFactor() As Single
If PropDPIScale = True Then
    GetScaleXFactor = PixelsPerDIP_X()
    If GetScaleXFactor <= 0! Then GetScaleXFactor = 1!
Else
    GetScaleXFactor = 1!
End If
End Function

Private Function GetScaleYFactor() As Single
If PropDPIScale = True Then
    GetScaleYFactor = PixelsPerDIP_Y()
    If GetScaleYFactor <= 0! Then GetScaleYFactor = 1!
Else
    GetScaleYFactor = 1!
End If
End Function

Private Sub MeasureCaptionSize(ByVal hDC As Long, ByVal CapText As String, ByRef OutW As Long, ByRef OutH As Long)
OutW = 0
OutH = 0
If Len(CapText) = 0 Or hDC = 0 Then Exit Sub
Dim hOldFont As Long
If m_FontHandle <> 0 Then hOldFont = SelectObject(hDC, m_FontHandle)
Dim CalcRC As RECT, Flags As Long
Flags = DT_CALCRECT Or DT_SINGLELINE
If PropUseMnemonic = False Then Flags = Flags Or DT_NOPREFIX
If PropRightToLeft = True Then Flags = Flags Or DT_RTLREADING
DrawText hDC, StrPtr(CapText), -1&, CalcRC, Flags
OutW = CalcRC.Right - CalcRC.Left
OutH = CalcRC.Bottom - CalcRC.Top
If OutW < 0 Then OutW = 0
If OutH < 0 Then OutH = 0
If m_FontHandle <> 0 Then SelectObject hDC, hOldFont
End Sub

Private Sub ApplyAutoSize()
If PropAutoSize = False Or UserControl.hWnd = 0 Then Exit Sub
Static InProc As Boolean
If InProc = True Then Exit Sub
InProc = True

Dim Sx As Single, Sy As Single
Sx = GetScaleXFactor()
Sy = GetScaleYFactor()

Dim SwW As Long, SwH As Long, Gap As Long, PadX As Long, PadY As Long
SwW = CLng(CDbl(PropSwitchWidth) * CDbl(Sx))
SwH = CLng(CDbl(PropSwitchHeight) * CDbl(Sy))
Gap = CLng(CDbl(PropTextGap) * CDbl(Sx))
PadX = CLng(4# * CDbl(Sx))
PadY = CLng(3# * CDbl(Sy))
If SwW < 12 Then SwW = 12
If SwH < 8 Then SwH = 8
If PadX < 2 Then PadX = 2
If PadY < 2 Then PadY = 2

Dim CapText As String
CapText = EffectiveCaption()

Dim TextW As Long, TextH As Long
If Len(CapText) > 0 Then
    Dim hMemDC As Long
    hMemDC = CreateCompatibleDC(0&)
    If hMemDC <> 0 Then
        Call MeasureCaptionSize(hMemDC, CapText, TextW, TextH)
        DeleteDC hMemDC
    End If
End If

Dim TargetW As Long, TargetH As Long
If Len(CapText) = 0 Then
    TargetW = SwW + PadX * 2
    TargetH = SwH + PadY * 2
Else
    TargetW = PadX * 2 + SwW + Gap + TextW + 2
    TargetH = IIf(SwH > TextH, SwH, TextH) + PadY * 2
End If
If TargetW < SwW + PadX * 2 Then TargetW = SwW + PadX * 2
If TargetH < SwH + PadY * 2 Then TargetH = SwH + PadY * 2
If TargetW > 16000 Then TargetW = 16000
If TargetH > 16000 Then TargetH = 16000

On Error Resume Next
With UserControl
    .Size .ScaleX(TargetW, vbPixels, vbTwips), .ScaleY(TargetH, vbPixels, vbTwips)
End With
On Error GoTo 0
InProc = False
End Sub

Private Sub InvalidateView()
If UserControl.hWnd <> 0 Then
    InvalidateRect UserControl.hWnd, 0&, 0&
    If m_DesignMode = True Then UserControl.Refresh
End If
End Sub

Private Sub StopAnimationTimer()
If m_AnimActive = True Then
    m_AnimActive = False
    If UserControl.hWnd <> 0 Then KillTimer UserControl.hWnd, TIMER_ID_ANIM
End If
End Sub

Private Sub StartAnimation(ByVal TargetOn As Boolean)
Dim TargetPos As Single
TargetPos = IIf(TargetOn, 1!, 0!)
m_AnimTargetPos = TargetPos
If PropAnimated = False Or m_DesignMode = True Or UserControl.hWnd = 0 Then
    Call StopAnimationTimer
    m_AnimPos = TargetPos
    Exit Sub
End If
m_AnimStartPos = m_AnimPos
m_AnimStartTick = GetTickCount()
m_AnimActive = True
SetTimer UserControl.hWnd, TIMER_ID_ANIM, ANIM_INTERVAL_MS, 0&
End Sub

Private Sub StepAnimation()
If m_AnimActive = False Then Exit Sub
Dim NowTick As Double, StartTick As Double, ElapsedMs As Double
NowTick = CLngToULng(GetTickCount())
StartTick = CLngToULng(m_AnimStartTick)
If NowTick >= StartTick Then
    ElapsedMs = NowTick - StartTick
Else
    ElapsedMs = (4294967296# - StartTick) + NowTick
End If
If ElapsedMs >= CDbl(ANIM_DURATION_MS) Then
    m_AnimPos = m_AnimTargetPos
    Call StopAnimationTimer
Else
    Dim T As Single, InvT As Single, Eased As Single
    T = CSng(ElapsedMs / CDbl(ANIM_DURATION_MS))
    InvT = 1! - T
    Eased = 1! - (InvT * InvT * InvT)
    m_AnimPos = m_AnimStartPos + (m_AnimTargetPos - m_AnimStartPos) * Eased
End If
Call InvalidateView
End Sub

Private Sub RequestUserToggle(ByVal ForceTarget As Long)
If UserControl.Enabled = False Or PropLocked = True Then Exit Sub
Dim TargetVal As Boolean
If ForceTarget < 0 Then
    TargetVal = Not PropValue
ElseIf ForceTarget = 0 Then
    TargetVal = False
Else
    TargetVal = True
End If
If TargetVal = PropValue Then Exit Sub
If CanPropertyChange("Value") = False Then Exit Sub

Dim Cancel As Boolean
RaiseEvent BeforeToggle(Cancel)
If Cancel = True Then Exit Sub
If UserControl.hWnd = 0 Then Exit Sub

PropValue = TargetVal
UserControl.PropertyChanged "Value"
On Error Resume Next
UserControl.Extender.DataChanged = True
On Error GoTo 0
Call StartAnimation(PropValue)
Call OnControlInfoChanged(Me)
If PropAutoSize = True Then Call ApplyAutoSize
Call InvalidateView
RaiseEvent Change
If UserControl.hWnd <> 0 Then RaiseEvent Click
End Sub

Private Function MakeARGB(ByVal Alpha As Byte, ByVal ColorRGB As Long) As Long
Dim R As Long, G As Long, B As Long
R = ColorRGB And &HFF&
G = (ColorRGB And &HFF00&) \ &H100&
B = (ColorRGB And &HFF0000) \ &H10000
If Alpha >= 128 Then
    MakeARGB = ((CLng(Alpha And &H7F&) * &H1000000) Or &H80000000) Or (R * &H10000) Or (G * &H100&) Or B
Else
    MakeARGB = (CLng(Alpha) * &H1000000) Or (R * &H10000) Or (G * &H100&) Or B
End If
End Function

Private Function BlendColorRGB(ByVal Color1 As Long, ByVal Color2 As Long, ByVal T As Single) As Long
If T <= 0! Then
    BlendColorRGB = Color1
    Exit Function
ElseIf T >= 1! Then
    BlendColorRGB = Color2
    Exit Function
End If
Dim R1 As Long, G1 As Long, B1 As Long
Dim R2 As Long, G2 As Long, B2 As Long
Dim R As Long, G As Long, B As Long
R1 = Color1 And &HFF&
G1 = (Color1 And &HFF00&) \ &H100&
B1 = (Color1 And &HFF0000) \ &H10000
R2 = Color2 And &HFF&
G2 = (Color2 And &HFF00&) \ &H100&
B2 = (Color2 And &HFF0000) \ &H10000
R = CLng(CSng(R1) + CSng(R2 - R1) * T)
G = CLng(CSng(G1) + CSng(G2 - G1) * T)
B = CLng(CSng(B1) + CSng(B2 - B1) * T)
If R < 0 Then R = 0 Else If R > 255 Then R = 255
If G < 0 Then G = 0 Else If G > 255 Then G = 255
If B < 0 Then B = 0 Else If B > 255 Then B = 255
BlendColorRGB = R Or (G * &H100&) Or (B * &H10000)
End Function

Private Function CreateRoundedRectPath(ByVal X As Single, ByVal Y As Single, ByVal W As Single, ByVal H As Single, ByVal Radius As Single) As Long
Dim Path As Long
If W <= 0! Or H <= 0! Then Exit Function
Dim D As Single
D = Radius * 2!
If D > W Then D = W
If D > H Then D = H
If D < 1! Then D = 1!
If GdipCreatePath(FILL_MODE_ALTERNATE, Path) <> 0 Then Exit Function
GdipAddPathArc Path, X, Y, D, D, 180!, 90!
GdipAddPathArc Path, X + W - D, Y, D, D, 270!, 90!
GdipAddPathArc Path, X + W - D, Y + H - D, D, D, 0!, 90!
GdipAddPathArc Path, X, Y + H - D, D, D, 90!, 90!
GdipClosePathFigure Path
CreateRoundedRectPath = Path
End Function

Private Function EffectivePlacement() As TglTextPlacementConstants
If PropRightToLeft = False Then
    EffectivePlacement = PropTextPlacement
Else
    Select Case PropTextPlacement
        Case TglTextAfter: EffectivePlacement = TglTextBefore
        Case TglTextBefore: EffectivePlacement = TglTextAfter
        Case TglTextBeforeSplit: EffectivePlacement = TglTextAfterSplit
        Case TglTextAfterSplit: EffectivePlacement = TglTextBeforeSplit
        Case Else: EffectivePlacement = PropTextPlacement
    End Select
End If
End Function

Private Sub PaintSurface(ByVal TargetDC As Long)
If TargetDC = 0 Or UserControl.hWnd = 0 Then Exit Sub
If m_InPaint = True Then Exit Sub
m_InPaint = True

Dim RC As RECT
GetClientRect UserControl.hWnd, RC
Dim ClientW As Long, ClientH As Long
ClientW = RC.Right - RC.Left
ClientH = RC.Bottom - RC.Top
If ClientW <= 0 Or ClientH <= 0 Then
    m_InPaint = False
    Exit Sub
End If

Dim hMemDC As Long, hBmp As Long, hBmpOld As Long
hMemDC = CreateCompatibleDC(TargetDC)
If hMemDC = 0 Then
    m_InPaint = False
    Exit Sub
End If
hBmp = CreateCompatibleBitmap(TargetDC, ClientW, ClientH)
If hBmp = 0 Then
    DeleteDC hMemDC
    m_InPaint = False
    Exit Sub
End If
hBmpOld = SelectObject(hMemDC, hBmp)

' 1. Fill background (plus parent pass-through when Transparent = True)
Dim hBrush As Long
hBrush = CreateSolidBrush(WinColor(PropBackColor))
If hBrush <> 0 Then
    FillRect hMemDC, RC, hBrush
    DeleteObject hBrush
End If

If PropTransparent = True Then
    If m_DesignMode = False Then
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

' 2. Compute switch and caption geometry
Dim Sx As Single, Sy As Single
Sx = GetScaleXFactor()
Sy = GetScaleYFactor()

Dim SwW As Long, SwH As Long, Gap As Long, PadX As Long
SwW = CLng(CDbl(PropSwitchWidth) * CDbl(Sx))
SwH = CLng(CDbl(PropSwitchHeight) * CDbl(Sy))
Gap = CLng(CDbl(PropTextGap) * CDbl(Sx))
PadX = CLng(4# * CDbl(Sx))
If SwW > ClientW - 2 Then SwW = ClientW - 2
If SwH > ClientH - 2 Then SwH = ClientH - 2
If SwW < 8 Then SwW = 8
If SwH < 6 Then SwH = 6
If SwH > SwW Then SwH = SwW
If PadX < 1 Then PadX = 1
If ClientW <= SwW + PadX * 2 Then PadX = (ClientW - SwW) \ 2
If PadX < 0 Then PadX = 0

Dim CapText As String
CapText = EffectiveCaption()

Dim SwLeft As Long, SwTop As Long
SwTop = (ClientH - SwH) \ 2

Dim TextRC As RECT, HasTextRect As Boolean
Dim AlignRight As Boolean
If Len(CapText) = 0 Then
    SwLeft = (ClientW - SwW) \ 2
Else
    Dim TextW As Long, TextH As Long, EffPlace As TglTextPlacementConstants
    EffPlace = EffectivePlacement()
    TextRC.Top = 0
    TextRC.Bottom = ClientH
    Select Case EffPlace
        Case TglTextAfter
            SwLeft = PadX
            TextRC.Left = SwLeft + SwW + Gap
            TextRC.Right = ClientW - PadX
            AlignRight = False
            HasTextRect = CBool(TextRC.Right > TextRC.Left)
        Case TglTextBefore
            Call MeasureCaptionSize(hMemDC, CapText, TextW, TextH)
            Dim MaxTextW As Long
            MaxTextW = ClientW - PadX * 2 - SwW - Gap
            If MaxTextW < 0 Then MaxTextW = 0
            If TextW > MaxTextW Then TextW = MaxTextW
            TextRC.Left = PadX
            TextRC.Right = PadX + TextW
            SwLeft = TextRC.Right + Gap
            AlignRight = False
            HasTextRect = CBool(TextRC.Right > TextRC.Left)
        Case TglTextBeforeSplit
            SwLeft = ClientW - PadX - SwW
            If SwLeft < PadX Then SwLeft = PadX
            TextRC.Left = PadX
            TextRC.Right = SwLeft - Gap
            AlignRight = False
            HasTextRect = CBool(TextRC.Right > TextRC.Left)
        Case TglTextAfterSplit
            SwLeft = PadX
            TextRC.Left = SwLeft + SwW + Gap
            TextRC.Right = ClientW - PadX
            AlignRight = True
            HasTextRect = CBool(TextRC.Right > TextRC.Left)
    End Select
End If

' 3. Compute state colors and thumb position
Dim TPos As Single
TPos = m_AnimPos
If TPos < 0! Then TPos = 0!
If TPos > 1! Then TPos = 1!
If PropRightToLeft = True Then TPos = 1! - TPos

Dim rgbOn As Long, rgbOff As Long, rgbBorder As Long, rgbThumbOn As Long, rgbThumbOff As Long
Dim rgbTrack As Long, rgbThumb As Long
Dim IsPressedActive As Boolean
IsPressedActive = CBool(UserControl.Enabled = True And PropLocked = False And ((m_MousePressed = True And m_MouseInside = True) Or m_KeyPressed = True))

rgbOn = WinColor(PropOnColor)
rgbOff = WinColor(PropOffColor)
rgbBorder = WinColor(PropBorderColor)
rgbThumbOn = WinColor(PropThumbColor)
If PropStyle = TglStyleModern Then
    rgbThumbOff = WinColor(PropOffThumbColor)
Else
    rgbThumbOff = rgbThumbOn
End If

If UserControl.Enabled = False Then
    Dim rgbDisFace As Long, rgbDisText As Long
    rgbDisFace = WinColor(vbButtonFace)
    rgbDisText = WinColor(vbGrayText)
    rgbOn = BlendColorRGB(rgbOn, rgbDisFace, 0.55!)
    rgbOff = BlendColorRGB(rgbOff, rgbDisFace, 0.5!)
    rgbBorder = BlendColorRGB(rgbBorder, rgbDisFace, 0.45!)
    rgbThumbOn = BlendColorRGB(rgbThumbOn, rgbDisFace, 0.25!)
    rgbThumbOff = BlendColorRGB(rgbThumbOff, rgbDisText, 0.5!)
ElseIf IsPressedActive = True Then
    rgbOn = BlendColorRGB(rgbOn, RGB(0, 0, 0), 0.14!)
    rgbOff = BlendColorRGB(rgbOff, RGB(0, 0, 0), 0.1!)
ElseIf m_Hovering = True And PropLocked = False Then
    rgbOn = BlendColorRGB(rgbOn, RGB(255, 255, 255), 0.1!)
    rgbOff = BlendColorRGB(rgbOff, RGB(0, 0, 0), 0.06!)
End If

Dim AnimVal As Single
AnimVal = m_AnimPos
If AnimVal < 0! Then AnimVal = 0!
If AnimVal > 1! Then AnimVal = 1!
rgbThumb = BlendColorRGB(rgbThumbOff, rgbThumbOn, AnimVal)

Dim TrackAlphaOff As Byte, TrackAlpha As Long
If PropStyle = TglStyleModern Then
    If m_Hovering = True And UserControl.Enabled = True And PropLocked = False Then
        TrackAlphaOff = 30
    Else
        TrackAlphaOff = 0
    End If
    rgbTrack = BlendColorRGB(WinColor(vbButtonFace), rgbOn, AnimVal)
    TrackAlpha = CLng(TrackAlphaOff) + CLng(CSng(255 - CLng(TrackAlphaOff)) * AnimVal)
    If TrackAlpha < 0 Then TrackAlpha = 0 Else If TrackAlpha > 255 Then TrackAlpha = 255
Else
    rgbTrack = BlendColorRGB(rgbOff, rgbOn, AnimVal)
    TrackAlpha = 255&
End If

Dim TrackStroke As Single
TrackStroke = 1.25! * Sx
If TrackStroke < 1! Then TrackStroke = 1!

' Thumb geometry inside pill
Dim BaseInset As Single, ThumbDia As Single, Travel As Single, ThumbX As Single, ThumbY As Single, ThumbW As Single
BaseInset = CSng(SwH) * 0.16!
If BaseInset < 2! Then BaseInset = 2!
If PropStyle = TglStyleModern And AnimVal < 0.5! And UserControl.Enabled = True Then
    ' Slightly smaller crisp thumb when Off in Fluent style; expands smoothly on hover/press/On
    Dim ExtraShrink As Single
    ExtraShrink = (1! - AnimVal * 2!) * CSng(SwH) * 0.04!
    If m_Hovering = True Or IsPressedActive = True Then ExtraShrink = ExtraShrink * 0.35!
    ThumbDia = CSng(SwH) - (BaseInset + ExtraShrink) * 2!
Else
    ThumbDia = CSng(SwH) - BaseInset * 2!
End If
If ThumbDia < 4! Then ThumbDia = 4!

ThumbW = ThumbDia
If IsPressedActive = True Then
    ThumbW = ThumbDia * 1.18!
    If ThumbW > CSng(SwW) * 0.6! Then ThumbW = CSng(SwW) * 0.6!
End If
ThumbY = CSng(SwTop) + (CSng(SwH) - ThumbDia) / 2!
Travel = CSng(SwW) - ThumbW - BaseInset * 2!
If Travel < 0! Then Travel = 0!
ThumbX = CSng(SwLeft) + BaseInset + Travel * TPos

' Focus rect check (respect Windows UISF_HIDEFOCUS)
Dim ShowFocus As Boolean
If m_HasFocus = True Then
    If (SendMessage(UserControl.hWnd, WM_QUERYUISTATE, 0&, ByVal 0&) And UISF_HIDEFOCUS) = 0 Then
        ShowFocus = True
    End If
End If

' 4. Paint pill switch using GDI+ anti-aliasing (with GDI fallback if GDI+ unavailable)
If m_GdipToken <> 0 Then
    Dim gfx As Long, pathPill As Long, brFill As Long, penBorder As Long, brThumb As Long
    If GdipCreateFromHDC(hMemDC, gfx) = 0 And gfx <> 0 Then
        GdipSetSmoothingMode gfx, SMOOTHING_MODE_ANTIALIAS
        GdipSetPixelOffsetMode gfx, PIXEL_OFFSET_MODE_HALF

        Dim HalfStroke As Single
        If PropStyle = TglStyleModern And AnimVal < 0.99! Then
            HalfStroke = TrackStroke / 2!
        Else
            HalfStroke = 0!
        End If
        pathPill = CreateRoundedRectPath(CSng(SwLeft) + HalfStroke, CSng(SwTop) + HalfStroke, CSng(SwW) - HalfStroke * 2!, CSng(SwH) - HalfStroke * 2!, (CSng(SwH) - HalfStroke * 2!) / 2!)
        If pathPill <> 0 Then
            If TrackAlpha > 0 Then
                If GdipCreateSolidFill(MakeARGB(CByte(TrackAlpha), rgbTrack), brFill) = 0 And brFill <> 0 Then
                    GdipFillPath gfx, brFill, pathPill
                    GdipDeleteBrush brFill
                    brFill = 0
                End If
            End If
            If PropStyle = TglStyleModern And AnimVal < 0.99! Then
                Dim BorderAlpha As Long
                BorderAlpha = CLng(255! * (1! - AnimVal))
                If BorderAlpha > 255 Then BorderAlpha = 255
                If BorderAlpha > 0 Then
                    If GdipCreatePen1(MakeARGB(CByte(BorderAlpha), rgbBorder), TrackStroke, UNIT_PIXEL, penBorder) = 0 And penBorder <> 0 Then
                        GdipDrawPath gfx, penBorder, pathPill
                        GdipDeletePen penBorder
                        penBorder = 0
                    End If
                End If
            End If
            GdipDeletePath pathPill
            pathPill = 0
        End If

        ' Draw thumb pill/circle
        If GdipCreateSolidFill(MakeARGB(255, rgbThumb), brThumb) = 0 And brThumb <> 0 Then
            If IsPressedActive = True And ThumbW > ThumbDia + 0.5! Then
                Dim pathThumb As Long
                pathThumb = CreateRoundedRectPath(ThumbX, ThumbY, ThumbW, ThumbDia, ThumbDia / 2!)
                If pathThumb <> 0 Then
                    GdipFillPath gfx, brThumb, pathThumb
                    GdipDeletePath pathThumb
                Else
                    GdipFillEllipse gfx, brThumb, ThumbX, ThumbY, ThumbW, ThumbDia
                End If
            Else
                GdipFillEllipse gfx, brThumb, ThumbX, ThumbY, ThumbW, ThumbDia
            End If
            GdipDeleteBrush brThumb
            brThumb = 0
        End If

        If ShowFocus = True And ClientW > 4 And ClientH > 4 Then
            Dim pathFocus As Long, penFocus As Long
            pathFocus = CreateRoundedRectPath(0.5!, 0.5!, CSng(ClientW) - 1!, CSng(ClientH) - 1!, 4!)
            If pathFocus <> 0 Then
                If GdipCreatePen1(MakeARGB(150, WinColor(vbHighlight)), 1!, UNIT_PIXEL, penFocus) = 0 And penFocus <> 0 Then
                    GdipDrawPath gfx, penFocus, pathFocus
                    GdipDeletePen penFocus
                End If
                GdipDeletePath pathFocus
            End If
        End If

        GdipDeleteGraphics gfx
    End If
Else
    Dim hPenGdi As Long, hOldPenGdi As Long, hBrGdi As Long, hOldBrGdi As Long
    hBrGdi = CreateSolidBrush(rgbTrack)
    hPenGdi = CreatePen(PS_SOLID, 1&, IIf(PropStyle = TglStyleModern And Not PropValue, rgbBorder, rgbTrack))
    hOldBrGdi = SelectObject(hMemDC, hBrGdi)
    hOldPenGdi = SelectObject(hMemDC, hPenGdi)
    RoundRect hMemDC, SwLeft, SwTop, SwLeft + SwW, SwTop + SwH, SwH, SwH
    SelectObject hMemDC, hOldBrGdi
    SelectObject hMemDC, hOldPenGdi
    DeleteObject hBrGdi
    DeleteObject hPenGdi

    hBrGdi = CreateSolidBrush(rgbThumb)
    hPenGdi = CreatePen(PS_SOLID, 1&, rgbThumb)
    hOldBrGdi = SelectObject(hMemDC, hBrGdi)
    hOldPenGdi = SelectObject(hMemDC, hPenGdi)
    Ellipse hMemDC, CLng(ThumbX), CLng(ThumbY), CLng(ThumbX + ThumbW), CLng(ThumbY + ThumbDia)
    SelectObject hMemDC, hOldBrGdi
    SelectObject hMemDC, hOldPenGdi
    DeleteObject hBrGdi
    DeleteObject hPenGdi
End If

' 5. Draw Unicode caption
If HasTextRect = True And Len(CapText) > 0 Then
    Dim hOldFont As Long, OldBkMode As Long, OldTextColor As Long
    If m_FontHandle <> 0 Then hOldFont = SelectObject(hMemDC, m_FontHandle)
    OldBkMode = SetBkMode(hMemDC, TRANSPARENT_MODE)
    If UserControl.Enabled = True Then
        OldTextColor = SetTextColor(hMemDC, WinColor(PropForeColor))
    Else
        OldTextColor = SetTextColor(hMemDC, WinColor(vbGrayText))
    End If
    Dim DtFlags As Long
    DtFlags = DT_SINGLELINE Or DT_VCENTER Or DT_END_ELLIPSIS
    If AlignRight = True Then
        DtFlags = DtFlags Or DT_RIGHT
    Else
        DtFlags = DtFlags Or DT_LEFT
    End If
    If PropRightToLeft = True Then DtFlags = DtFlags Or DT_RTLREADING
    If PropUseMnemonic = False Then
        DtFlags = DtFlags Or DT_NOPREFIX
    ElseIf (SendMessage(UserControl.hWnd, WM_QUERYUISTATE, 0&, ByVal 0&) And UISF_HIDEACCEL) <> 0 Then
        DtFlags = DtFlags Or DT_HIDEPREFIX
    End If
    DrawText hMemDC, StrPtr(CapText), -1&, TextRC, DtFlags
    SetTextColor hMemDC, OldTextColor
    SetBkMode hMemDC, OldBkMode
    If m_FontHandle <> 0 Then SelectObject hMemDC, hOldFont
End If

BitBlt TargetDC, 0&, 0&, ClientW, ClientH, hMemDC, 0&, 0&, SRCCOPY
SelectObject hMemDC, hBmpOld
DeleteObject hBmp
DeleteDC hMemDC

m_InPaint = False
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
    Case WM_SHOWWINDOW
        If wParam = 0 Then
            Call StopAnimationTimer
            Call DeActivateIPAO(Me)
        End If
    Case WM_DESTROY
        Call StopAnimationTimer
        Call DeActivateIPAO(Me)
    Case WM_SETFOCUS
        m_HasFocus = True
        Call ActivateIPAO(Me)
        Call InvalidateView
    Case WM_KILLFOCUS
        m_HasFocus = False
        m_KeyPressed = False
        m_KeyDownRepeat = False
        m_MousePressed = False
        m_MouseInside = False
        Call DeActivateIPAO(Me)
        Call InvalidateView
    Case WM_KEYDOWN
        m_KeyDownRepeat = CBool((lParam And &H40000000) <> 0)
    Case WM_LBUTTONDBLCLK
        If UserControl.Enabled = True And PropLocked = False Then
            m_MousePressed = True
            m_MouseInside = True
            Call InvalidateView
        End If
    Case WM_CAPTURECHANGED, WM_CANCELMODE
        If m_MousePressed = True Or m_KeyPressed = True Then
            m_MousePressed = False
            m_MouseInside = False
            m_KeyPressed = False
            Call InvalidateView
        End If
    Case WM_TIMER
        If wParam = TIMER_ID_ANIM Then
            Call StepAnimation
            Handled = True
            IWinSubclass_WndProc = 0
            Exit Function
        End If
    Case WM_MOVE, WM_THEMECHANGED, WM_UPDATEUISTATE
        Call InvalidateView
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
        If m_Hovering = True Then
            m_Hovering = False
            Call InvalidateView
            If PropMouseTrack = True Then RaiseEvent MouseLeave
        End If
End Select
Handled = False
End Function
