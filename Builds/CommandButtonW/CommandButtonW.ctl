VERSION 5.00
Begin VB.UserControl CommandButtonW 
   ClientHeight    =   1800
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   DefaultCancel   =   -1  'True
   HasDC           =   0   'False
   PropertyPages   =   "CommandButtonW.ctx":0000
   ScaleHeight     =   120
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   160
   ToolboxBitmap   =   "CommandButtonW.ctx":0035
   Begin VB.Timer TimerImageList 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "CommandButtonW"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

#Const ImplementThemedGraphical = True

#If False Then
Private CmdImageListAlignmentLeft, CmdImageListAlignmentRight, CmdImageListAlignmentTop, CmdImageListAlignmentBottom, CmdImageListAlignmentCenter
Private CmdDrawModeNormal, CmdDrawModeOwnerDraw
#End If
Private Const BUTTON_IMAGELIST_ALIGN_LEFT As Long = 0
Private Const BUTTON_IMAGELIST_ALIGN_RIGHT As Long = 1
Private Const BUTTON_IMAGELIST_ALIGN_TOP As Long = 2
Private Const BUTTON_IMAGELIST_ALIGN_BOTTOM As Long = 3
Private Const BUTTON_IMAGELIST_ALIGN_CENTER As Long = 4
Public Enum CmdImageListAlignmentConstants
    CmdImageListAlignmentLeft = BUTTON_IMAGELIST_ALIGN_LEFT
    CmdImageListAlignmentRight = BUTTON_IMAGELIST_ALIGN_RIGHT
    CmdImageListAlignmentTop = BUTTON_IMAGELIST_ALIGN_TOP
    CmdImageListAlignmentBottom = BUTTON_IMAGELIST_ALIGN_BOTTOM
    CmdImageListAlignmentCenter = BUTTON_IMAGELIST_ALIGN_CENTER
End Enum

Public Enum CmdDrawModeConstants
    CmdDrawModeNormal = 0
    CmdDrawModeOwnerDraw = 1
End Enum

Private Type TACCEL
    FVirt As Byte
    Key As Integer
    Cmd As Integer
End Type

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

Private Type SIZEAPI
    CX As Long
    CY As Long
End Type

Private Type BUTTON_SPLITINFO
    Mask As Long
    hImageListGlyph As Long
    uSplitStyle As Long
    Size As SIZEAPI
End Type

Private Type BUTTON_IMAGELIST
    hImageList As Long
    RCMargin As RECT
    uAlign As Long
End Type

Private Type NMHDR
    hWndFrom As Long
    IDFrom As Long
    Code As Long
End Type

Private Type NMCUSTOMDRAW
    hdr As NMHDR
    dwDrawStage As Long
    hDC As Long
    RC As RECT
    dwItemSpec As Long
    uItemState As Long
    lItemlParam As Long
End Type

Private Type NMBCHOTITEM
    hdr As NMHDR
    dwFlags As Long
End Type

Private Type DRAWITEMSTRUCT
    CtlType As Long
    CtlID As Long
    ItemID As Long
    ItemAction As Long
    ItemState As Long
    hWndItem As Long
    hDC As Long
    RCItem As RECT
    ItemData As Long
End Type

Public Event Click()
Attribute Click.VB_Description = "Occurs when the user presses and then releases a mouse button over an object."
Attribute Click.VB_UserMemId = -600
Public Event HotChanged()
Attribute HotChanged.VB_Description = "Occurs when the command button control's hot state changes."
Public Event DropDown()
Public Event OwnerDraw(ByVal DisplayAsDefault As Boolean, ByVal Action As Long, ByVal State As Long, ByVal hDC As Long, ByVal Left As Long, ByVal Top As Long, ByVal Right As Long, ByVal Bottom As Long)
Public Event PreviewKeyDown(ByVal KeyCode As Integer, ByRef IsInputKey As Boolean)
Public Event PreviewKeyUp(ByVal KeyCode As Integer, ByRef IsInputKey As Boolean)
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
Public Event MouseLeave()
Public Event OLECompleteDrag(Effect As Long)
Public Event OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Event OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
Public Event OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
Public Event OLESetData(Data As DataObject, DataFormat As Integer)
Public Event OLEStartDrag(Data As DataObject, AllowedEffects As Long)
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function CreateAcceleratorTable Lib "user32" Alias "CreateAcceleratorTableW" (ByVal lpAccel As Long, ByVal cEntries As Long) As Long
Private Declare Function DestroyAcceleratorTable Lib "user32" (ByVal hAccel As Long) As Long
Private Declare Function VkKeyScan Lib "user32" Alias "VkKeyScanW" (ByVal cChar As Integer) As Integer
Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExW" (ByVal dwExStyle As Long, ByVal lpClassName As Long, ByVal lpWindowName As Long, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByRef lpParam As Any) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Private Declare Function SetFocusAPI Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function MoveWindow Lib "user32" (ByVal hWnd As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
Private Declare Function LockWindowUpdate Lib "user32" (ByVal hWndLock As Long) As Long
Private Declare Function EnableWindow Lib "user32" (ByVal hWnd As Long, ByVal fEnable As Long) As Long
Private Declare Function RedrawWindow Lib "user32" (ByVal hWnd As Long, ByVal lprcUpdate As Long, ByVal hrgnUpdate As Long, ByVal fuRedraw As Long) As Long
Private Declare Function InvalidateRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As Any, ByVal bErase As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function SetBkMode Lib "gdi32" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function ExtSelectClipRgn Lib "gdi32" (ByVal hDC As Long, ByVal hRgn As Long, ByVal fnMode As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreatePatternBrush Lib "gdi32" (ByVal hBitmap As Long) As Long
Private Declare Function ImageList_Create Lib "comctl32" (ByVal MinCX As Long, ByVal MinCY As Long, ByVal Flags As Long, ByVal cInitial As Long, ByVal cGrow As Long) As Long
Private Declare Function ImageList_Add Lib "comctl32" (ByVal hImageList As Long, ByVal hBmpImage As Long, ByVal hBMMask As Long) As Long
Private Declare Function ImageList_ReplaceIcon Lib "comctl32" (ByVal hImageList As Long, ByVal i As Long, ByVal hIcon As Long) As Long
Private Declare Function ImageList_Destroy Lib "comctl32" (ByVal hImageList As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function MapWindowPoints Lib "user32" (ByVal hWndFrom As Long, ByVal hWndTo As Long, ByRef lppt As Any, ByVal cPoints As Long) As Long
Private Declare Function SetViewportOrgEx Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByRef lpPoint As POINTAPI) As Long
Private Declare Function SetActiveWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetAncestor Lib "user32" (ByVal hWnd As Long, ByVal gaFlags As Long) As Long
Private Declare Function LoadCursor Lib "user32" Alias "LoadCursorW" (ByVal hInstance As Long, ByVal lpCursorName As Any) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function TransparentBlt Lib "msimg32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal XSrc As Long, ByVal YSrc As Long, ByVal nWidthSrc As Long, ByVal nHeightSrc As Long, ByVal crTransparent As Long) As Long
Private Declare Function DrawState Lib "user32" Alias "DrawStateW" (ByVal hDC As Long, ByVal hBrush As Long, ByVal lpDrawStateProc As Long, ByVal lData As Long, ByVal wData As Long, ByVal X As Long, ByVal Y As Long, ByVal CX As Long, ByVal CY As Long, ByVal fFlags As Long) As Long
Private Declare Function DrawFocusRect Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT) As Long
Private Declare Function DrawFrameControl Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT, ByVal nCtlType As Long, ByVal nFlags As Long) As Long
Private Declare Function DrawEdge Lib "user32" (ByVal hDC As Long, ByRef qRC As RECT, ByVal Edge As Long, ByVal grfFlags As Long) As Long
Private Declare Function DrawText Lib "user32" Alias "DrawTextW" (ByVal hDC As Long, ByVal lpchText As Long, ByVal nCount As Long, ByRef lpRect As RECT, ByVal uFormat As Long) As Long

#If ImplementThemedGraphical = True Then

Private Enum UxThemeButtonParts
    BP_PUSHBUTTON = 1
    BP_RADIOBUTTON = 2
    BP_CHECKBOX = 3
    BP_GROUPBOX = 4
    BP_USERBUTTON = 5
End Enum

Private Enum UxThemeButtonStates
    PBS_NORMAL = 1
    PBS_HOT = 2
    PBS_PRESSED = 3
    PBS_DISABLED = 4
    PBS_DEFAULTED = 5
End Enum

Private Const DTT_TEXTCOLOR As Long = 1
Private Type DTTOPTS
    dwSize As Long
    dwFlags As Long
    crText As Long
    crBorder As Long
    crShadow As Long
    eTextShadowType As Long
    PTShadowOffset As POINTAPI
    iBorderSize As Long
    iFontPropId As Long
    iColorPropId As Long
    iStateId As Long
    fApplyOverlay As Long
    iGlowSize As Long
    pfnDrawTextCallback As Long
    lParam As Long
End Type

Private Declare Function IsThemeBackgroundPartiallyTransparent Lib "uxtheme" (ByVal Theme As Long, ByVal iPartId As Long, ByVal iStateId As Long) As Long
Private Declare Function DrawThemeParentBackground Lib "uxtheme" (ByVal hWnd As Long, ByVal hDC As Long, ByRef pRect As RECT) As Long
Private Declare Function DrawThemeBackground Lib "uxtheme" (ByVal Theme As Long, ByVal hDC As Long, ByVal iPartId As Long, ByVal iStateId As Long, ByRef pRect As RECT, ByRef pClipRect As RECT) As Long
Private Declare Function DrawThemeText Lib "uxtheme" (ByVal Theme As Long, ByVal hDC As Long, ByVal iPartId As Long, ByVal iStateId As Long, ByVal pszText As Long, ByVal iCharCount As Long, ByVal dwTextFlags As Long, ByVal dwTextFlags2 As Long, ByRef pRect As RECT) As Long
Private Declare Function DrawThemeTextEx Lib "uxtheme" (ByVal Theme As Long, ByVal hDC As Long, ByVal iPartId As Long, ByVal iStateId As Long, ByVal pszText As Long, ByVal iCharCount As Long, ByVal dwTextFlags As Long, ByRef lpRect As RECT, ByRef lpOptions As DTTOPTS) As Long
Private Declare Function GetThemeBackgroundRegion Lib "uxtheme" (ByVal Theme As Long, ByVal hDC As Long, ByVal iPartId As Long, ByVal iStateId As Long, ByRef pRect As RECT, ByRef hRgn As Long) As Long
Private Declare Function GetThemeBackgroundContentRect Lib "uxtheme" (ByVal Theme As Long, ByVal hDC As Long, ByVal iPartId As Long, ByVal iStateId As Long, ByRef pBoundingRect As RECT, ByRef pContentRect As RECT) As Long
Private Declare Function OpenThemeData Lib "uxtheme" (ByVal hWnd As Long, ByVal pszClassList As Long) As Long
Private Declare Function CloseThemeData Lib "uxtheme" (ByVal Theme As Long) As Long

#End If

Private Const ICC_STANDARD_CLASSES As Long = &H4000
Private Const RDW_UPDATENOW As Long = &H100, RDW_INVALIDATE As Long = &H1, RDW_ERASE As Long = &H4, RDW_ALLCHILDREN As Long = &H80
Private Const HWND_DESKTOP As Long = &H0
Private Const FALT As Long = &H10
Private Const FVIRTKEY As Long = &H1
Private Const GWL_STYLE As Long = (-16)
Private Const WS_VISIBLE As Long = &H10000000
Private Const WS_CHILD As Long = &H40000000
Private Const WS_EX_RTLREADING As Long = &H2000
Private Const SW_HIDE As Long = &H0
Private Const GA_ROOT As Long = 2
Private Const WM_NOTIFY As Long = &H4E
Private Const WM_SETFOCUS As Long = &H7
Private Const WM_KILLFOCUS As Long = &H8
Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101
Private Const WM_CHAR As Long = &H102
Private Const WM_SYSKEYDOWN As Long = &H104
Private Const WM_SYSKEYUP As Long = &H105
Private Const WM_UNICHAR As Long = &H109, UNICODE_NOCHAR As Long = &HFFFF&
Private Const WM_IME_CHAR As Long = &H286
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202
Private Const WM_MBUTTONDOWN As Long = &H207
Private Const WM_MBUTTONUP As Long = &H208
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_RBUTTONUP As Long = &H205
Private Const WM_LBUTTONDBLCLK As Long = &H203
Private Const WM_MOUSEMOVE As Long = &H200
Private Const WM_MOUSELEAVE As Long = &H2A3
Private Const WM_COMMAND As Long = &H111
Private Const WM_DRAWITEM As Long = &H2B, ODT_BUTTON As Long = &H4, ODS_SELECTED As Long = &H1, ODS_DISABLED As Long = &H4, ODS_FOCUS As Long = &H10, ODS_NOACCEL As Long = &H100, ODS_NOFOCUSRECT As Long = &H200
Private Const WM_DESTROY As Long = &H2
Private Const WM_MOVE As Long = &H3
Private Const WM_NCDESTROY As Long = &H82
Private Const WM_THEMECHANGED As Long = &H31A
Private Const WM_SETFONT As Long = &H30
Private Const WM_SETCURSOR As Long = &H20, HTCLIENT As Long = 1
Private Const WM_CTLCOLORSTATIC As Long = &H138
Private Const WM_CTLCOLORBTN As Long = &H135
Private Const WM_PAINT As Long = &HF
Private Const WM_GETTEXTLENGTH As Long = &HE
Private Const WM_GETTEXT As Long = &HD
Private Const WM_SETTEXT As Long = &HC
Private Const DFC_BUTTON As Long = &H4, DFCS_BUTTONPUSH As Long = &H10, DFCS_INACTIVE As Long = &H100, DFCS_PUSHED As Long = &H200, DFCS_ADJUSTRECT As Long = &H2000, DFCS_FLAT As Long = &H4000
Private Const BS_TEXT As Long = &H0
Private Const BS_PUSHBUTTON As Long = &H0
Private Const BS_DEFPUSHBUTTON As Long = &H1
Private Const BS_OWNERDRAW As Long = &HB
Private Const BS_SPLITBUTTON As Long = &HC
Private Const BS_ICON As Long = &H40
Private Const BS_BITMAP As Long = &H80
Private Const BS_LEFT As Long = &H100
Private Const BS_RIGHT As Long = &H200
Private Const BS_CENTER As Long = &H300
Private Const BS_TOP As Long = &H400
Private Const BS_VCENTER As Long = &HC00
Private Const BS_BOTTOM As Long = &H800
Private Const BS_MULTILINE As Long = &H2000
Private Const BS_NOTIFY As Long = &H4000
Private Const BS_FLAT As Long = &H8000&
Private Const BM_GETSTATE As Long = &HF2
Private Const BM_SETSTATE As Long = &HF3
Private Const BM_GETIMAGE As Long = &HF6
Private Const BM_SETIMAGE As Long = &HF7
Private Const BM_CLICK As Long = &HF5
Private Const BCM_FIRST As Long = &H1600
Private Const BCM_GETIDEALSIZE As Long = (BCM_FIRST + 1)
Private Const BCM_SETIMAGELIST As Long = (BCM_FIRST + 2)
Private Const BCM_GETIMAGELIST As Long = (BCM_FIRST + 3)
Private Const BCM_SETDROPDOWNSTATE As Long = (BCM_FIRST + 6)
Private Const BCM_SETSPLITINFO As Long = (BCM_FIRST + 7)
Private Const BCM_GETSPLITINFO As Long = (BCM_FIRST + 8)
Private Const BCM_SETSHIELD As Long = (BCM_FIRST + 12)
Private Const BST_PUSHED As Long = &H4
Private Const BST_HOT As Long = &H200
Private Const BST_DROPDOWNPUSHED As Long = &H400
Private Const BCCL_NOGLYPH As Long = (-1) ' Contrary to MSDN it even works on Windows XP
Private Const BCSIF_GLYPH As Long = &H1
Private Const BCSIF_IMAGE As Long = &H2
Private Const BCSIF_STYLE As Long = &H4
Private Const BCSIF_SIZE As Long = &H8
Private Const BCSS_NOSPLIT As Long = &H1
Private Const BCSS_STRETCH As Long = &H2
Private Const BCSS_ALIGNLEFT As Long = &H4
Private Const BCSS_IMAGE As Long = &H8
Private Const BN_CLICKED As Long = 0
Private Const BN_DOUBLECLICKED As Long = 5
Private Const BCN_FIRST As Long = -1250
Private Const BCN_HOTITEMCHANGE As Long = (BCN_FIRST + 1)
Private Const BCN_DROPDOWN As Long = (BCN_FIRST + 2)
Private Const HICF_MOUSE As Long = &H1
Private Const HICF_ENTERING As Long = &H10
Private Const HICF_LEAVING As Long = &H20
Private Const IMAGE_BITMAP As Long = 0
Private Const IMAGE_ICON As Long = 1
Private Const DT_LEFT As Long = &H0
Private Const DT_CENTER As Long = &H1
Private Const DT_RIGHT As Long = &H2
Private Const DT_WORDBREAK As Long = &H10
Private Const DT_SINGLELINE As Long = &H20
Private Const DT_CALCRECT As Long = &H400
Private Const DT_RTLREADING As Long = &H20000
Private Const DT_HIDEPREFIX As Long = &H100000
Private Const NM_FIRST As Long = 0
Private Const NM_CUSTOMDRAW As Long = (NM_FIRST - 12)
Private Const CDDS_PREPAINT As Long = &H1
Private Const CDRF_DODEFAULT As Long = &H0
Private Const CDRF_SKIPDEFAULT As Long = &H4
Private Const CDIS_SELECTED As Long = &H1
Private Const CDIS_DISABLED As Long = &H4
Private Const CDIS_FOCUS As Long = &H10
Private Const CDIS_DEFAULT As Long = &H20
Private Const CDIS_HOT As Long = &H40
Private Const CDIS_SHOWKEYBOARDCUES As Long = &H200
Private Const RGN_DIFF As Long = 4
Private Const RGN_COPY As Long = 5
Private Const DST_ICON As Long = &H3
Private Const DST_BITMAP As Long = &H4
Private Const DSS_DISABLED As Long = &H20
Private Const BDR_RAISEDOUTER As Long = &H1
Private Const BF_LEFT As Long = &H1
Private Const BF_RIGHT As Long = &H4
Private Const BF_TOP As Long = &H2
Private Const BF_BOTTOM As Long = &H8
Private Const BF_RECT As Long = (BF_LEFT Or BF_TOP Or BF_RIGHT Or BF_BOTTOM)
Private Const BF_ADJUST As Long = &H2000
Private Const BF_MONO As Long = &H8000&
Implements IWinSubclass
Implements OLEGuids.IObjectSafety
Implements OLEGuids.IOleInPlaceActiveObjectVB
Implements OLEGuids.IOleControlVB
Implements OLEGuids.IPerPropertyBrowsingVB
Private CommandButtonHandle As Long
Private CommandButtonTransparentBrush As Long
Private CommandButtonAcceleratorHandle As Long
Private CommandButtonValue As Boolean
Private CommandButtonFontHandle As Long
Private CommandButtonCharCodeCache As Long
Private CommandButtonMouseOver(0 To 1) As Boolean
Private CommandButtonDesignMode As Boolean
Private CommandButtonImageListHandle As Long
Private CommandButtonImageListGlyphHandle As Long, CommandButtonDefaultImageListGlyphHandle As Long
Private CommandButtonImageListObjectPointer As Long
Private CommandButtonEnabledVisualStyles As Boolean
Private UCNoSetFocusFwd As Boolean
Private DispIDMousePointer As Long
Private DispIDImageList As Long, ImageListArray() As String
Private PropDisplayAsDefault As Boolean
Private WithEvents PropFont As StdFont
Attribute PropFont.VB_VarHelpID = -1
Private PropVisualStyles As Boolean
Private PropMousePointer As Integer, PropMouseIcon As IPictureDisp
Private PropMouseTrack As Boolean
Private PropRightToLeft As Boolean
Private PropRightToLeftMode As CCRightToLeftModeConstants
Private PropImageListName As String, PropImageListInit As Boolean
Private PropImageListAlignment As CmdImageListAlignmentConstants
Private PropImageListMargin As Long
Private PropCaption As String
Private PropAlignment As VBRUN.AlignmentConstants
Private PropVerticalAlignment As CCVerticalAlignmentConstants
Private PropPicture As IPictureDisp
Private PropPictureAndCaption As Boolean
Private PropWordWrap As Boolean
Private PropBackColor As OLE_COLOR
Private PropTransparent As Boolean
Private PropUseThemeForeColor As Boolean
Private PropSplitButton As Boolean
Private PropSplitButtonAlignment As CCLeftRightAlignmentConstants
Private PropSplitButtonNoSplit As Boolean
Private PropSplitButtonGlyph As IPictureDisp
Private CommandButtonShield As Boolean
Private PropStyle As VBRUN.ButtonConstants
Private PropDisabledPicture As IPictureDisp
Private PropDownPicture As IPictureDisp
Private PropUseMaskColor As Boolean
Private PropMaskColor As OLE_COLOR
Private PropDrawMode As CmdDrawModeConstants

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
            Case vbKeyUp, vbKeyDown, vbKeyLeft, vbKeyRight, vbKeyPageDown, vbKeyPageUp, vbKeyHome, vbKeyEnd, vbKeyTab, vbKeyReturn, vbKeyEscape
                If IsInputKey = True Then
                    SendMessage hWnd, wMsg, wParam, ByVal lParam
                    Handled = True
                End If
        End Select
    End If
End Sub

Private Sub IOleControlVB_GetControlInfo(ByRef Handled As Boolean, ByRef AccelCount As Integer, ByRef AccelTable As Long, ByRef Flags As Long)
    Static CmdID As Integer
    If CommandButtonAcceleratorHandle <> 0 Then
        DestroyAcceleratorTable CommandButtonAcceleratorHandle
        CommandButtonAcceleratorHandle = 0
    End If
    If CommandButtonHandle <> 0 Then
        Dim Accel As Integer, AccelArray() As TACCEL, AccelRefCount As Long
        Accel = AccelCharCode(Me.Caption)
        If Accel <> 0 Then
            ReDim Preserve AccelArray(0 To AccelRefCount)
            With AccelArray(AccelRefCount)
                .FVirt = FALT Or FVIRTKEY
                If CmdID <= 0 Or CmdID >= 32000 Then CmdID = 1000 Else CmdID = CmdID + 100
                .Cmd = CmdID
                .Key = (VkKeyScan(Accel) And &HFF&)
            End With
            AccelRefCount = AccelRefCount + 1
        End If
        If AccelRefCount > 0 Then
            AccelCount = AccelRefCount
            CommandButtonAcceleratorHandle = CreateAcceleratorTable(VarPtr(AccelArray(0)), AccelCount)
            AccelTable = CommandButtonAcceleratorHandle
            Flags = 0
            Handled = True
        End If
    End If
End Sub

Private Sub IOleControlVB_OnMnemonic(ByRef Handled As Boolean, ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal Shift As Long)
    If CommandButtonHandle <> 0 And UserControl.Enabled = True And wMsg = WM_SYSKEYDOWN Then
        Dim Accel As Integer
        Accel = AccelCharCode(Me.Caption)
        If Accel <> 0 Then
            If (VkKeyScan(Accel) And &HFF&) = (wParam And &HFF&) Then
                Me.Value = True
                Handled = True
            End If
        End If
    End If
End Sub

Private Sub IPerPropertyBrowsingVB_GetDisplayString(ByRef Handled As Boolean, ByVal DispID As Long, ByRef DisplayName As String)
    If DispID = DispIDMousePointer Then
        Call ComCtlsIPPBSetDisplayStringMousePointer(PropMousePointer, DisplayName)
        Handled = True
    ElseIf DispID = DispIDImageList Then
        DisplayName = PropImageListName
        Handled = True
    End If
End Sub

Private Sub IPerPropertyBrowsingVB_GetPredefinedStrings(ByRef Handled As Boolean, ByVal DispID As Long, ByRef StringsOut() As String, ByRef CookiesOut() As Long)
    If DispID = DispIDMousePointer Then
        Call ComCtlsIPPBSetPredefinedStringsMousePointer(StringsOut(), CookiesOut())
        Handled = True
    ElseIf DispID = DispIDImageList Then
        On Error GoTo CATCH_EXCEPTION
        Call ComCtlsIPPBSetPredefinedStringsImageList(StringsOut(), CookiesOut(), UserControl.ParentControls, ImageListArray())
        On Error GoTo 0
        Handled = True
    End If
    Exit Sub
CATCH_EXCEPTION:
    Handled = False
End Sub

Private Sub IPerPropertyBrowsingVB_GetPredefinedValue(ByRef Handled As Boolean, ByVal DispID As Long, ByVal Cookie As Long, ByRef Value As Variant)
    If DispID = DispIDMousePointer Then
        Value = Cookie
        Handled = True
    ElseIf DispID = DispIDImageList Then
        If Cookie >= LBound(ImageListArray()) And Cookie < UBound(ImageListArray()) Then Value = ImageListArray(Cookie)
        Handled = True
    End If
End Sub

Private Sub UserControl_Initialize()
    Call ComCtlsLoadShellMod
    Call ComCtlsInitCC(ICC_STANDARD_CLASSES)
    Call SetVTableHandling(Me, VTableInterfaceInPlaceActiveObject)
    Call SetVTableHandling(Me, VTableInterfaceControl)
    Call SetVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
    ReDim ImageListArray(0) As String
End Sub

Private Sub UserControl_InitProperties()
    If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
    If DispIDImageList = 0 Then DispIDImageList = GetDispID(Me, "ImageList")
    On Error Resume Next
    CommandButtonDesignMode = Not Ambient.UserMode
    On Error GoTo 0
    PropDisplayAsDefault = False
    Set PropFont = CloneOLEFont(Ambient.Font)
    PropVisualStyles = True
    PropMousePointer = 0: Set PropMouseIcon = Nothing
    PropMouseTrack = False
    PropRightToLeft = Ambient.RightToLeft
    PropRightToLeftMode = CCRightToLeftModeVBAME
    If PropRightToLeft = True Then Me.RightToLeft = True
    PropImageListName = "(None)"
    If PropRightToLeft = False Then PropImageListAlignment = CmdImageListAlignmentLeft Else PropImageListAlignment = CmdImageListAlignmentRight
    PropImageListMargin = 0
    PropCaption = Ambient.DisplayName
    PropAlignment = vbCenter
    PropVerticalAlignment = CCVerticalAlignmentCenter
    Set PropPicture = Nothing
    PropPictureAndCaption = False
    PropWordWrap = True
    PropBackColor = vbButtonFace
    PropTransparent = False
    PropUseThemeForeColor = False
    PropSplitButton = False
    If PropRightToLeft = False Then PropSplitButtonAlignment = CCLeftRightAlignmentRight Else PropSplitButtonAlignment = CCLeftRightAlignmentLeft
    PropSplitButtonNoSplit = False
    Set PropSplitButtonGlyph = Nothing
    PropStyle = vbButtonStandard
    Set PropDisabledPicture = Nothing
    Set PropDownPicture = Nothing
    PropUseMaskColor = False
    PropMaskColor = &HC0C0C0
    PropDrawMode = CmdDrawModeNormal
    Call CreateCommandButton
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    If DispIDMousePointer = 0 Then DispIDMousePointer = GetDispID(Me, "MousePointer")
    If DispIDImageList = 0 Then DispIDImageList = GetDispID(Me, "ImageList")
    On Error Resume Next
    CommandButtonDesignMode = Not Ambient.UserMode
    On Error GoTo 0
    With PropBag
        PropDisplayAsDefault = .ReadProperty("Default", False)
        Set PropFont = .ReadProperty("Font", Nothing)
        PropVisualStyles = .ReadProperty("VisualStyles", True)
        Me.Appearance = .ReadProperty("Appearance", CCAppearance3D)
        Me.BackColor = .ReadProperty("BackColor", vbButtonFace)
        Me.ForeColor = .ReadProperty("ForeColor", vbButtonText)
        Me.Enabled = .ReadProperty("Enabled", True)
        Me.OLEDropMode = .ReadProperty("OLEDropMode", vbOLEDropNone)
        PropMousePointer = .ReadProperty("MousePointer", 0)
        Set PropMouseIcon = .ReadProperty("MouseIcon", Nothing)
        PropMouseTrack = .ReadProperty("MouseTrack", False)
        PropRightToLeft = .ReadProperty("RightToLeft", False)
        PropRightToLeftMode = .ReadProperty("RightToLeftMode", CCRightToLeftModeVBAME)
        If PropRightToLeft = True Then Me.RightToLeft = True
        PropImageListName = .ReadProperty("ImageList", "(None)")
        PropImageListAlignment = .ReadProperty("ImageListAlignment", CmdImageListAlignmentLeft)
        PropImageListMargin = .ReadProperty("ImageListMargin", 0)
        PropCaption = VarToStr(.ReadProperty("Caption", vbNullString))
        PropAlignment = .ReadProperty("Alignment", vbCenter)
        PropVerticalAlignment = .ReadProperty("VerticalAlignment", CCVerticalAlignmentCenter)
        Set PropPicture = .ReadProperty("Picture", Nothing)
        PropPictureAndCaption = .ReadProperty("PictureAndCaption", False)
        PropWordWrap = .ReadProperty("WordWrap", True)
        PropTransparent = .ReadProperty("Transparent", False)
        PropUseThemeForeColor = .ReadProperty("UseThemeForeColor", False)
        PropSplitButton = .ReadProperty("SplitButton", False)
        PropSplitButtonAlignment = .ReadProperty("SplitButtonAlignment", CCLeftRightAlignmentRight)
        PropSplitButtonNoSplit = .ReadProperty("SplitButtonNoSplit", False)
        Set PropSplitButtonGlyph = .ReadProperty("SplitButtonGlyph", Nothing)
        PropStyle = .ReadProperty("Style", vbButtonStandard)
        Set PropDisabledPicture = .ReadProperty("DisabledPicture", Nothing)
        Set PropDownPicture = .ReadProperty("DownPicture", Nothing)
        PropUseMaskColor = .ReadProperty("UseMaskColor", False)
        PropMaskColor = .ReadProperty("MaskColor", &HC0C0C0)
        PropDrawMode = .ReadProperty("DrawMode", CmdDrawModeNormal)
    End With
    Call CreateCommandButton
    Call SyncDesignTransparentBackColor
    If Not PropImageListName = "(None)" Then TimerImageList.Enabled = True
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    With PropBag
        .WriteProperty "Default", PropDisplayAsDefault, False
        .WriteProperty "Font", IIf(OLEFontIsEqual(PropFont, Ambient.Font) = False, PropFont, Nothing), Nothing
        .WriteProperty "VisualStyles", PropVisualStyles, True
        .WriteProperty "Appearance", Me.Appearance, CCAppearance3D
        .WriteProperty "BackColor", Me.BackColor, vbButtonFace
        .WriteProperty "ForeColor", Me.ForeColor, vbButtonText
        .WriteProperty "Enabled", Me.Enabled, True
        .WriteProperty "OLEDropMode", Me.OLEDropMode, vbOLEDropNone
        .WriteProperty "MousePointer", PropMousePointer, 0
        .WriteProperty "MouseIcon", PropMouseIcon, Nothing
        .WriteProperty "MouseTrack", PropMouseTrack, False
        .WriteProperty "RightToLeft", PropRightToLeft, False
        .WriteProperty "RightToLeftMode", PropRightToLeftMode, CCRightToLeftModeVBAME
        .WriteProperty "ImageList", PropImageListName, "(None)"
        .WriteProperty "ImageListAlignment", PropImageListAlignment, CmdImageListAlignmentLeft
        .WriteProperty "ImageListMargin", PropImageListMargin, 0
        .WriteProperty "Caption", StrToVar(PropCaption), vbNullString
        .WriteProperty "Alignment", PropAlignment, vbCenter
        .WriteProperty "VerticalAlignment", PropVerticalAlignment, CCVerticalAlignmentCenter
        .WriteProperty "Picture", PropPicture, Nothing
        .WriteProperty "PictureAndCaption", PropPictureAndCaption, False
        .WriteProperty "WordWrap", PropWordWrap, True
        .WriteProperty "Transparent", PropTransparent, False
        .WriteProperty "UseThemeForeColor", PropUseThemeForeColor, False
        .WriteProperty "SplitButton", PropSplitButton, False
        .WriteProperty "SplitButtonAlignment", PropSplitButtonAlignment, CCLeftRightAlignmentRight
        .WriteProperty "SplitButtonNoSplit", PropSplitButtonNoSplit, False
        .WriteProperty "SplitButtonGlyph", PropSplitButtonGlyph, Nothing
        .WriteProperty "Style", PropStyle, vbButtonStandard
        .WriteProperty "DisabledPicture", PropDisabledPicture, Nothing
        .WriteProperty "DownPicture", PropDownPicture, Nothing
        .WriteProperty "UseMaskColor", PropUseMaskColor, False
        .WriteProperty "MaskColor", PropMaskColor, &HC0C0C0
        .WriteProperty "DrawMode", PropDrawMode, CmdDrawModeNormal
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
    UserControl.OLEDrag
End Sub

Private Sub UserControl_AccessKeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyReturn, vbKeyEscape
            If UserControl.Enabled = True Then Me.Value = True
    End Select
End Sub

Private Sub UserControl_AmbientChanged(PropertyName As String)
    Select Case PropertyName
        Case "DisplayAsDefault"
            PropDisplayAsDefault = Ambient.DisplayAsDefault
            If CommandButtonHandle <> 0 Then
                Dim dwStyle As Long
                dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
                If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
                    If PropDisplayAsDefault = True Then
                        If Not (dwStyle And BS_DEFPUSHBUTTON) = BS_DEFPUSHBUTTON Then
                            SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle Or BS_DEFPUSHBUTTON
                            Me.Refresh
                        End If
                    Else
                        If (dwStyle And BS_DEFPUSHBUTTON) = BS_DEFPUSHBUTTON Then
                            SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle And Not BS_DEFPUSHBUTTON
                            Me.Refresh
                        End If
                    End If
                Else
                    Me.Refresh
                End If
            End If
        Case "BackColor", vbNullString
            If CommandButtonDesignMode = True And PropTransparent = True Then
                Call SyncDesignTransparentBackColor
                Me.Refresh
            End If
    End Select
End Sub

Private Sub UserControl_Show()
    If CommandButtonDesignMode = True And PropTransparent = True Then
        Call SyncDesignTransparentBackColor
        Me.Refresh
    End If
End Sub

Private Sub SyncDesignTransparentBackColor()
    If CommandButtonDesignMode = True Then
        If PropTransparent = True Then
            UserControl.BackColor = ComCtlsDesignContainerBackColor(UserControl.Extender, Ambient.BackColor)
        Else
            UserControl.BackColor = PropBackColor
        End If
    End If
End Sub

Private Sub UserControl_Resize()
    Static InProc As Boolean
    If InProc = True Then Exit Sub
    InProc = True
    With UserControl
        If DPICorrectionFactor() <> 1 Then Call SyncObjectRectsToContainer(Me)
        If CommandButtonHandle <> 0 Then
            If PropTransparent = True Then
                MoveWindow CommandButtonHandle, 0, 0, .ScaleWidth, .ScaleHeight, 0
                If CommandButtonTransparentBrush <> 0 Then
                    DeleteObject CommandButtonTransparentBrush
                    CommandButtonTransparentBrush = 0
                End If
                RedrawWindow CommandButtonHandle, 0, 0, RDW_UPDATENOW Or RDW_INVALIDATE Or RDW_ERASE
            Else
                MoveWindow CommandButtonHandle, 0, 0, .ScaleWidth, .ScaleHeight, 1
            End If
        End If
    End With
    InProc = False
End Sub

Private Sub UserControl_Hide()
Call DeActivateIPAO(Me)
End Sub

Private Sub UserControl_Terminate()
    TimerImageList.Enabled = False
    Call RemoveVTableHandling(Me, VTableInterfaceInPlaceActiveObject)
    Call RemoveVTableHandling(Me, VTableInterfaceControl)
    Call RemoveVTableHandling(Me, VTableInterfacePerPropertyBrowsing)
    Call DestroyCommandButton
    Call ComCtlsReleaseShellMod
End Sub

Private Sub TimerImageList_Timer()
    If PropImageListInit = False Then
        Me.ImageList = PropImageListName
        PropImageListInit = True
    End If
    TimerImageList.Enabled = False
End Sub

Public Property Get Name() As String
    Name = Ambient.DisplayName
End Property

Public Property Get Tag() As String
    Tag = Extender.Tag
End Property

Public Property Let Tag(ByVal Value As String)
    Extender.Tag = Value
End Property

Public Property Get Parent() As Object
    Set Parent = UserControl.Parent
End Property

Public Property Get Container() As Object
    Set Container = Extender.Container
End Property

Public Property Set Container(ByVal Value As Object)
    Set Extender.Container = Value
End Property

Public Property Get Left() As Single
    Left = Extender.Left
End Property

Public Property Let Left(ByVal Value As Single)
    Extender.Left = Value
End Property

Public Property Get Top() As Single
    Top = Extender.Top
End Property

Public Property Let Top(ByVal Value As Single)
    Extender.Top = Value
End Property

Public Property Get Width() As Single
    Width = Extender.Width
End Property

Public Property Let Width(ByVal Value As Single)
    Extender.Width = Value
End Property

Public Property Get Height() As Single
    Height = Extender.Height
End Property

Public Property Let Height(ByVal Value As Single)
    Extender.Height = Value
End Property

Public Property Get Visible() As Boolean
    Visible = Extender.Visible
End Property

Public Property Let Visible(ByVal Value As Boolean)
    Extender.Visible = Value
End Property

Public Property Get ToolTipText() As String
    ToolTipText = Extender.ToolTipText
End Property

Public Property Let ToolTipText(ByVal Value As String)
    Extender.ToolTipText = Value
End Property

Public Property Get HelpContextID() As Long
    HelpContextID = Extender.HelpContextID
End Property

Public Property Let HelpContextID(ByVal Value As Long)
    Extender.HelpContextID = Value
End Property

Public Property Get WhatsThisHelpID() As Long
    WhatsThisHelpID = Extender.WhatsThisHelpID
End Property

Public Property Let WhatsThisHelpID(ByVal Value As Long)
    Extender.WhatsThisHelpID = Value
End Property

Public Property Get DragIcon() As IPictureDisp
    Set DragIcon = Extender.DragIcon
End Property

Public Property Let DragIcon(ByVal Value As IPictureDisp)
    Extender.DragIcon = Value
End Property

Public Property Set DragIcon(ByVal Value As IPictureDisp)
    Set Extender.DragIcon = Value
End Property

Public Property Get DragMode() As Integer
    DragMode = Extender.DragMode
End Property

Public Property Let DragMode(ByVal Value As Integer)
    Extender.DragMode = Value
End Property

Public Sub Drag(Optional ByRef Action As Variant)
    If IsMissing(Action) Then Extender.Drag Else Extender.Drag Action
End Sub

Public Sub SetFocus()
    Extender.SetFocus
End Sub

Public Sub ZOrder(Optional ByRef Position As Variant)
    If IsMissing(Position) Then Extender.ZOrder Else Extender.ZOrder Position
End Sub

Public Property Get hWnd() As Long
    Attribute hWnd.VB_UserMemId = -515
    hWnd = CommandButtonHandle
End Property

Public Property Get hWndUserControl() As Long
    hWndUserControl = UserControl.hWnd
End Property

Public Property Get Font() As StdFont
    Attribute Font.VB_UserMemId = -512
    Set Font = PropFont
End Property

Public Property Let Font(ByVal NewFont As StdFont)
    Set Me.Font = NewFont
End Property

Public Property Set Font(ByVal NewFont As StdFont)
    If NewFont Is Nothing Then Set NewFont = CloneOLEFont(Ambient.Font) Else Set NewFont = CloneOLEFont(NewFont)
    Dim OldFontHandle As Long
    Set PropFont = NewFont
    OldFontHandle = CommandButtonFontHandle
    CommandButtonFontHandle = CreateGDIFontFromOLEFont(PropFont)
    If CommandButtonHandle <> 0 Then SendMessage CommandButtonHandle, WM_SETFONT, CommandButtonFontHandle, ByVal 1&
    If OldFontHandle <> 0 Then DeleteObject OldFontHandle
    UserControl.PropertyChanged "Font"
End Property

Private Sub PropFont_FontChanged(ByVal PropertyName As String)
    Dim OldFontHandle As Long
    OldFontHandle = CommandButtonFontHandle
    CommandButtonFontHandle = CreateGDIFontFromOLEFont(PropFont)
    If CommandButtonHandle <> 0 Then SendMessage CommandButtonHandle, WM_SETFONT, CommandButtonFontHandle, ByVal 1&
    If OldFontHandle <> 0 Then DeleteObject OldFontHandle
    UserControl.PropertyChanged "Font"
End Sub

Public Property Get VisualStyles() As Boolean
    VisualStyles = PropVisualStyles
End Property

Public Property Let VisualStyles(ByVal Value As Boolean)
    PropVisualStyles = Value
    CommandButtonEnabledVisualStyles = EnabledVisualStyles()
    If CommandButtonHandle <> 0 And CommandButtonEnabledVisualStyles = True Then
        If PropVisualStyles = True Then
            ActivateVisualStyles CommandButtonHandle
        Else
            RemoveVisualStyles CommandButtonHandle
        End If
        Me.Refresh
    End If
    UserControl.PropertyChanged "VisualStyles"
End Property

Public Property Get Appearance() As CCAppearanceConstants
    Attribute Appearance.VB_UserMemId = -520
    Appearance = UserControl.Appearance
End Property

Public Property Let Appearance(ByVal Value As CCAppearanceConstants)
    Dim PrevForeColor As OLE_COLOR
    PrevForeColor = UserControl.ForeColor
    Select Case Value
        Case CCAppearanceFlat, CCAppearance3D
            UserControl.Appearance = Value
        Case Else
            Err.Raise 380
    End Select
    If PrevForeColor = vbButtonText Or PrevForeColor = vbWindowText Then
        UserControl.ForeColor = IIf(UserControl.Appearance = CCAppearanceFlat, vbWindowText, vbButtonText)
    Else
        UserControl.ForeColor = PrevForeColor
    End If
    If CommandButtonDesignMode = True And PropTransparent = True Then
        Call SyncDesignTransparentBackColor
    Else
        UserControl.BackColor = PropBackColor
    End If
    If CommandButtonHandle <> 0 Then
        Dim dwStyle As Long
        dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
        If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
            If UserControl.Appearance = CCAppearanceFlat Then
                If Not (dwStyle And BS_FLAT) = BS_FLAT Then dwStyle = dwStyle Or BS_FLAT
            Else
                If (dwStyle And BS_FLAT) = BS_FLAT Then dwStyle = dwStyle And Not BS_FLAT
            End If
            SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
        End If
    End If
    Me.Refresh
    UserControl.PropertyChanged "Appearance"
End Property

Public Property Get BackColor() As OLE_COLOR
    Attribute BackColor.VB_UserMemId = -501
    BackColor = PropBackColor
End Property

Public Property Let BackColor(ByVal Value As OLE_COLOR)
    PropBackColor = Value
    If CommandButtonDesignMode = False Or PropTransparent = False Then UserControl.BackColor = PropBackColor
    Me.Refresh
    UserControl.PropertyChanged "BackColor"
End Property

Public Property Get ForeColor() As OLE_COLOR
    Attribute ForeColor.VB_UserMemId = -513
    ForeColor = UserControl.ForeColor
End Property

Public Property Let ForeColor(ByVal Value As OLE_COLOR)
    UserControl.ForeColor = Value
    Me.Refresh
    UserControl.PropertyChanged "ForeColor"
End Property

Public Property Get UseThemeForeColor() As Boolean
    Attribute UseThemeForeColor.VB_Description = "Returns/sets a value that determines whether visual styles use the theme text color instead of ForeColor."
    UseThemeForeColor = PropUseThemeForeColor
End Property

Public Property Let UseThemeForeColor(ByVal Value As Boolean)
    PropUseThemeForeColor = Value
    Me.Refresh
    UserControl.PropertyChanged "UseThemeForeColor"
End Property

Public Property Get Enabled() As Boolean
    Attribute Enabled.VB_UserMemId = -514
    Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
    UserControl.Enabled = Value
    If CommandButtonHandle <> 0 Then EnableWindow CommandButtonHandle, IIf(Value = True, 1, 0)
    UserControl.PropertyChanged "Enabled"
End Property

Public Property Get OLEDropMode() As OLEDropModeConstants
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
            If CommandButtonDesignMode = True Then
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
    MouseTrack = PropMouseTrack
End Property

Public Property Let MouseTrack(ByVal Value As Boolean)
    PropMouseTrack = Value
    UserControl.PropertyChanged "MouseTrack"
End Property

Public Property Get RightToLeft() As Boolean
    Attribute RightToLeft.VB_UserMemId = -611
    RightToLeft = PropRightToLeft
End Property

Public Property Let RightToLeft(ByVal Value As Boolean)
    PropRightToLeft = Value
    UserControl.RightToLeft = PropRightToLeft
    Call ComCtlsCheckRightToLeft(PropRightToLeft, UserControl.RightToLeft, PropRightToLeftMode)
    Dim dwMask As Long
    If PropRightToLeft = True Then dwMask = WS_EX_RTLREADING
    If CommandButtonHandle <> 0 Then
        Call ComCtlsSetRightToLeft(CommandButtonHandle, dwMask)
        If PropRightToLeft = False Then
            If PropImageListAlignment = CmdImageListAlignmentRight Then Me.ImageListAlignment = CmdImageListAlignmentLeft
            If PropAlignment = vbRightJustify Then Me.Alignment = vbLeftJustify
            If PropSplitButtonAlignment = CCLeftRightAlignmentLeft Then Me.SplitButtonAlignment = CCLeftRightAlignmentRight
        Else
            If PropImageListAlignment = CmdImageListAlignmentLeft Then Me.ImageListAlignment = CmdImageListAlignmentRight
            If PropAlignment = vbLeftJustify Then Me.Alignment = vbRightJustify
            If PropSplitButtonAlignment = CCLeftRightAlignmentRight Then Me.SplitButtonAlignment = CCLeftRightAlignmentLeft
        End If
    End If
    UserControl.PropertyChanged "RightToLeft"
End Property

Public Property Get RightToLeftMode() As CCRightToLeftModeConstants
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

Public Property Get ImageList() As Variant
    If CommandButtonDesignMode = False Then
        If PropImageListInit = False And CommandButtonImageListObjectPointer = 0 Then
            If Not PropImageListName = "(None)" Then Me.ImageList = PropImageListName
            PropImageListInit = True
        End If
        Set ImageList = PropImageListControl
    Else
        ImageList = PropImageListName
    End If
End Property

Public Property Set ImageList(ByVal Value As Variant)
    Me.ImageList = Value
End Property

Public Property Let ImageList(ByVal Value As Variant)
    If CommandButtonHandle <> 0 Then
        ' The image list should contain either a single image to be used for all states or
        ' individual images for each state. The following states are defined as following:
        ' PBS_NORMAL = 1
        ' PBS_HOT = 2
        ' PBS_PRESSED = 3
        ' PBS_DISABLED = 4
        ' PBS_DEFAULTED = 5
        ' PBS_STYLUSHOT = 6
        Dim Success As Boolean, Handle As Long
        On Error Resume Next
        If IsObject(Value) Then
            If TypeName(Value) = "ImageList" Then
                Handle = Value.hImageList
                Success = CBool(Err.Number = 0 And Handle <> 0)
            End If
            If Success = True Then
                Call SetImageList(Handle)
                CommandButtonImageListObjectPointer = ObjPtr(Value)
                PropImageListName = ProperControlName(Value)
            End If
        ElseIf VarType(Value) = vbString Then
            Dim ControlEnum As Object, CompareName As String
            For Each ControlEnum In UserControl.ParentControls
                If TypeName(ControlEnum) = "ImageList" Then
                    CompareName = ProperControlName(ControlEnum)
                    If CompareName = Value And Not CompareName = vbNullString Then
                        Err.Clear
                        Handle = ControlEnum.hImageList
                        Success = CBool(Err.Number = 0 And Handle <> 0)
                        If Success = True Then
                            Call SetImageList(Handle)
                            If CommandButtonDesignMode = False Then CommandButtonImageListObjectPointer = ObjPtr(ControlEnum)
                            PropImageListName = Value
                            Exit For
                        ElseIf CommandButtonDesignMode = True Then
                            PropImageListName = Value
                            Success = True
                            Exit For
                        End If
                    End If
                End If
            Next ControlEnum
        End If
        On Error GoTo 0
        If Success = False Then
            Call SetImageList(BCCL_NOGLYPH)
            CommandButtonImageListObjectPointer = 0
            PropImageListName = "(None)"
        ElseIf Handle = 0 Then
            Call SetImageList(BCCL_NOGLYPH)
        End If
    End If
    UserControl.PropertyChanged "ImageList"
End Property

Public Property Get ImageListAlignment() As CmdImageListAlignmentConstants
    ImageListAlignment = PropImageListAlignment
End Property

Public Property Let ImageListAlignment(ByVal Value As CmdImageListAlignmentConstants)
    Select Case Value
        Case CmdImageListAlignmentLeft, CmdImageListAlignmentRight, CmdImageListAlignmentTop, CmdImageListAlignmentBottom, CmdImageListAlignmentCenter
            PropImageListAlignment = Value
        Case Else
            Err.Raise 380
    End Select
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 1 Then
        If Not PropImageListControl Is Nothing Then
            Me.ImageList = PropImageListControl
        ElseIf Not PropImageListName = "(None)" Then
            Me.ImageList = PropImageListName
        End If
    End If
    UserControl.PropertyChanged "ImageListAlignment"
End Property

Public Property Get ImageListMargin() As Single
    ImageListMargin = UserControl.ScaleX(PropImageListMargin, vbPixels, vbContainerSize)
End Property

Public Property Let ImageListMargin(ByVal Value As Single)
    If Value < 0 Then
        If CommandButtonDesignMode = True Then
            MsgBox "Invalid property value", vbCritical + vbOKOnly
            Exit Property
        Else
            Err.Raise 380
        End If
    End If
    PropImageListMargin = CLng(UserControl.ScaleX(Value, vbContainerSize, vbPixels))
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 1 Then
        If Not PropImageListControl Is Nothing Then
            Me.ImageList = PropImageListControl
        ElseIf Not PropImageListName = "(None)" Then
            Me.ImageList = PropImageListName
        End If
    End If
    UserControl.PropertyChanged "ImageListMargin"
End Property

Public Property Get Caption() As String
    Attribute Caption.VB_UserMemId = -518
    Attribute Caption.VB_MemberFlags = "200"
    If CommandButtonHandle <> 0 Then
        Dim Length As Long
        Length = SendMessage(CommandButtonHandle, WM_GETTEXTLENGTH, 0, ByVal 0&)
        If Length > 0 Then
            Caption = String$(Length, vbNullChar)
            SendMessage CommandButtonHandle, WM_GETTEXT, Length + 1, ByVal StrPtr(Caption)
        Else
            Caption = vbNullString
        End If
    Else
        Caption = PropCaption
    End If
End Property

Public Property Let Caption(ByVal Value As String)
    PropCaption = Value
    If CommandButtonHandle <> 0 Then
        If Len(PropCaption) > 0 Then
            SendMessage CommandButtonHandle, WM_SETTEXT, 0, ByVal StrPtr(PropCaption)
        Else
            SendMessage CommandButtonHandle, WM_SETTEXT, 0, ByVal StrPtr("")
        End If
        Call OnControlInfoChanged(Me)
    End If
    UserControl.PropertyChanged "Caption"
End Property

Public Property Get Alignment() As VBRUN.AlignmentConstants
    Alignment = PropAlignment
End Property

Public Property Let Alignment(ByVal Value As VBRUN.AlignmentConstants)
    Select Case Value
        Case vbLeftJustify, vbCenter, vbRightJustify
            PropAlignment = Value
        Case Else
            Err.Raise 380
    End Select
    If CommandButtonHandle <> 0 Then
        Dim dwStyle As Long
        dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
        If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
            If (dwStyle And BS_LEFT) = BS_LEFT Then dwStyle = dwStyle And Not BS_LEFT
            If (dwStyle And BS_CENTER) = BS_CENTER Then dwStyle = dwStyle And Not BS_CENTER
            If (dwStyle And BS_RIGHT) = BS_RIGHT Then dwStyle = dwStyle And Not BS_RIGHT
            Select Case PropAlignment
                Case vbLeftJustify
                    dwStyle = dwStyle Or BS_LEFT
                Case vbCenter
                    dwStyle = dwStyle Or BS_CENTER
                Case vbRightJustify
                    dwStyle = dwStyle Or BS_RIGHT
            End Select
            SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
            Me.Refresh
        End If
    End If
    UserControl.PropertyChanged "Alignment"
End Property

Public Property Get VerticalAlignment() As CCVerticalAlignmentConstants
    VerticalAlignment = PropVerticalAlignment
End Property

Public Property Let VerticalAlignment(ByVal Value As CCVerticalAlignmentConstants)
    Select Case Value
        Case CCVerticalAlignmentTop, CCVerticalAlignmentCenter, CCVerticalAlignmentBottom
            PropVerticalAlignment = Value
        Case Else
            Err.Raise 380
    End Select
    If CommandButtonHandle <> 0 Then
        Dim dwStyle As Long
        dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
        If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
            If (dwStyle And BS_TOP) = BS_TOP Then dwStyle = dwStyle And Not BS_TOP
            If (dwStyle And BS_VCENTER) = BS_VCENTER Then dwStyle = dwStyle And Not BS_VCENTER
            If (dwStyle And BS_BOTTOM) = BS_BOTTOM Then dwStyle = dwStyle And Not BS_BOTTOM
            Select Case PropVerticalAlignment
                Case CCVerticalAlignmentTop
                    dwStyle = dwStyle Or BS_TOP
                Case CCVerticalAlignmentCenter
                    dwStyle = dwStyle Or BS_VCENTER
                Case CCVerticalAlignmentBottom
                    dwStyle = dwStyle Or BS_BOTTOM
            End Select
            SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
            Me.Refresh
        End If
    End If
    UserControl.PropertyChanged "VerticalAlignment"
End Property

Public Property Get Picture() As IPictureDisp
    Set Picture = PropPicture
End Property

Public Property Let Picture(ByVal Value As IPictureDisp)
    Set Me.Picture = Value
End Property

Public Property Set Picture(ByVal Value As IPictureDisp)
    Dim dwStyle As Long
    If Value Is Nothing Then
        Set PropPicture = Nothing
        If CommandButtonHandle <> 0 And CommandButtonImageListHandle = 0 Then
            dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
            If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
                If (dwStyle And BS_ICON) = BS_ICON Then dwStyle = dwStyle And Not BS_ICON
                If (dwStyle And BS_BITMAP) = BS_BITMAP Then dwStyle = dwStyle And Not BS_BITMAP
                SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_ICON, ByVal 0&
                SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_BITMAP, ByVal 0&
                SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
                Me.Refresh
            End If
        End If
    Else
        Set UserControl.Picture = Value
        Set PropPicture = UserControl.Picture
        Set UserControl.Picture = Nothing
        If CommandButtonHandle <> 0 And CommandButtonImageListHandle = 0 Then
            dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
            If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
                If (dwStyle And BS_ICON) = BS_ICON Then dwStyle = dwStyle And Not BS_ICON
                If (dwStyle And BS_BITMAP) = BS_BITMAP Then dwStyle = dwStyle And Not BS_BITMAP
                If PropPicture.Handle <> 0 Then
                    If PropPicture.Type = vbPicTypeIcon Then
                        If Not (PropPictureAndCaption = True And ComCtlsSupportLevel() >= 2) Then dwStyle = dwStyle Or BS_ICON
                        SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
                        SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_BITMAP, ByVal 0&
                        SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_ICON, ByVal PropPicture.Handle
                    Else
                        If Not (PropPictureAndCaption = True And ComCtlsSupportLevel() >= 2) Then dwStyle = dwStyle Or BS_BITMAP
                        SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
                        SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_ICON, ByVal 0&
                        SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_BITMAP, ByVal PropPicture.Handle
                    End If
                Else
                    SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_ICON, ByVal 0&
                    SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_BITMAP, ByVal 0&
                    SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
                End If
                Me.Refresh
            End If
        End If
    End If
    If CommandButtonHandle <> 0 Then
        If dwStyle = 0 Then dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
        If (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then Me.Refresh
    End If
    UserControl.PropertyChanged "Picture"
End Property

Public Property Get PictureAndCaption() As Boolean
    PictureAndCaption = PropPictureAndCaption
End Property

Public Property Let PictureAndCaption(ByVal Value As Boolean)
    PropPictureAndCaption = Value
    Set Me.Picture = PropPicture
    UserControl.PropertyChanged "PictureAndCaption"
End Property

Public Property Get WordWrap() As Boolean
    WordWrap = PropWordWrap
End Property

Public Property Let WordWrap(ByVal Value As Boolean)
    PropWordWrap = Value
    If CommandButtonHandle <> 0 Then
        Dim dwStyle As Long
        dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
        If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
            If PropWordWrap = True Then
                If Not (dwStyle And BS_MULTILINE) = BS_MULTILINE Then dwStyle = dwStyle Or BS_MULTILINE
            Else
                If (dwStyle And BS_MULTILINE) = BS_MULTILINE Then dwStyle = dwStyle And Not BS_MULTILINE
            End If
            SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
            Me.Refresh
        End If
    End If
    UserControl.PropertyChanged "WordWrap"
End Property

Public Property Get Transparent() As Boolean
    Transparent = PropTransparent
End Property

Public Property Let Transparent(ByVal Value As Boolean)
    PropTransparent = Value
    Call SyncDesignTransparentBackColor
    Me.Refresh
    UserControl.PropertyChanged "Transparent"
End Property

Public Property Get SplitButton() As Boolean
    SplitButton = PropSplitButton
End Property

Public Property Let SplitButton(ByVal Value As Boolean)
    PropSplitButton = Value
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 2 Then
        Dim dwStyle As Long
        dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
        If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
            If PropSplitButton = True Then
                If Not (dwStyle And BS_SPLITBUTTON) = BS_SPLITBUTTON Then dwStyle = dwStyle Or BS_SPLITBUTTON
            Else
                If (dwStyle And BS_SPLITBUTTON) = BS_SPLITBUTTON Then dwStyle = dwStyle And Not BS_SPLITBUTTON
            End If
            SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
            Me.Refresh
        End If
    End If
    UserControl.PropertyChanged "SplitButton"
End Property

Public Property Get SplitButtonAlignment() As CCLeftRightAlignmentConstants
    SplitButtonAlignment = PropSplitButtonAlignment
End Property

Public Property Let SplitButtonAlignment(ByVal Value As CCLeftRightAlignmentConstants)
    Select Case Value
        Case CCLeftRightAlignmentLeft, CCLeftRightAlignmentRight
            PropSplitButtonAlignment = Value
        Case Else
            Err.Raise 380
    End Select
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 2 Then
        Dim BTNSPLITINFO As BUTTON_SPLITINFO
        With BTNSPLITINFO
            .Mask = BCSIF_STYLE
            SendMessage CommandButtonHandle, BCM_GETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
            If PropSplitButtonAlignment = CCLeftRightAlignmentLeft Then
                If Not (.uSplitStyle And BCSS_ALIGNLEFT) = BCSS_ALIGNLEFT Then .uSplitStyle = .uSplitStyle Or BCSS_ALIGNLEFT
            Else
                If (.uSplitStyle And BCSS_ALIGNLEFT) = BCSS_ALIGNLEFT Then .uSplitStyle = .uSplitStyle And Not BCSS_ALIGNLEFT
            End If
        End With
        SendMessage CommandButtonHandle, BCM_SETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
        Me.Refresh
    End If
    UserControl.PropertyChanged "SplitButtonAlignment"
End Property

Public Property Get SplitButtonNoSplit() As Boolean
    SplitButtonNoSplit = PropSplitButtonNoSplit
End Property

Public Property Let SplitButtonNoSplit(ByVal Value As Boolean)
    PropSplitButtonNoSplit = Value
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 2 Then
        Dim BTNSPLITINFO As BUTTON_SPLITINFO
        With BTNSPLITINFO
            .Mask = BCSIF_STYLE
            SendMessage CommandButtonHandle, BCM_GETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
            If PropSplitButtonNoSplit = True Then
                If Not (.uSplitStyle And BCSS_NOSPLIT) = BCSS_NOSPLIT Then .uSplitStyle = .uSplitStyle Or BCSS_NOSPLIT
            Else
                If (.uSplitStyle And BCSS_NOSPLIT) = BCSS_NOSPLIT Then .uSplitStyle = .uSplitStyle And Not BCSS_NOSPLIT
            End If
        End With
        SendMessage CommandButtonHandle, BCM_SETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
        Me.Refresh
    End If
    UserControl.PropertyChanged "SplitButtonNoSplit"
End Property

Public Property Get SplitButtonGlyph() As IPictureDisp
    Set SplitButtonGlyph = PropSplitButtonGlyph
End Property

Public Property Let SplitButtonGlyph(ByVal Value As IPictureDisp)
    Set Me.SplitButtonGlyph = Value
End Property

Public Property Set SplitButtonGlyph(ByVal Value As IPictureDisp)
    Dim BTNSPLITINFO As BUTTON_SPLITINFO
    With BTNSPLITINFO
        .Mask = BCSIF_GLYPH Or BCSIF_STYLE
        If Value Is Nothing Then
            Set PropSplitButtonGlyph = Nothing
            If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 2 Then
                SendMessage CommandButtonHandle, BCM_GETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
                If (.uSplitStyle And BCSS_IMAGE) = BCSS_IMAGE Then .uSplitStyle = .uSplitStyle And Not BCSS_IMAGE
                .hImageListGlyph = CommandButtonDefaultImageListGlyphHandle
                SendMessage CommandButtonHandle, BCM_SETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
                Me.Refresh
            End If
        Else
            Set UserControl.Picture = Value
            Set PropSplitButtonGlyph = UserControl.Picture
            Set UserControl.Picture = Nothing
            If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 2 Then
                SendMessage CommandButtonHandle, BCM_GETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
                If (.uSplitStyle And BCSS_IMAGE) = BCSS_IMAGE Then .uSplitStyle = .uSplitStyle And Not BCSS_IMAGE
                .hImageListGlyph = CommandButtonDefaultImageListGlyphHandle
                SendMessage CommandButtonHandle, BCM_SETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
                If PropSplitButtonGlyph.Handle <> 0 Then
                    Dim GlyphCX As Long, GlyphCY As Long
                    GlyphCX = CHimetricToPixel_X(PropSplitButtonGlyph.Width)
                    GlyphCY = CHimetricToPixel_Y(PropSplitButtonGlyph.Height)
                    If GlyphCX > 0 And GlyphCY > 0 Then
                        Const ILC_MASK As Long = &H1, ILC_COLOR32 As Long = &H20
                        .hImageListGlyph = ImageList_Create(GlyphCX, GlyphCY, ILC_MASK Or ILC_COLOR32, 1, 0)
                        If .hImageListGlyph <> 0 Then
                            Dim GlyphAdded As Boolean
                            If PropSplitButtonGlyph.Type = vbPicTypeIcon Then
                                GlyphAdded = CBool(ImageList_ReplaceIcon(.hImageListGlyph, -1, PropSplitButtonGlyph.Handle) <> -1)
                            Else
                                Dim hBmpGlyph As Long
                                hBmpGlyph = BitmapHandleFromPicture(PropSplitButtonGlyph)
                                If hBmpGlyph <> 0 Then
                                    GlyphAdded = CBool(ImageList_Add(.hImageListGlyph, hBmpGlyph, 0) <> -1)
                                    DeleteObject hBmpGlyph
                                End If
                            End If
                            If GlyphAdded = True Then
                                .uSplitStyle = .uSplitStyle Or BCSS_IMAGE
                                .Mask = (.Mask Or BCSIF_IMAGE) And Not BCSIF_GLYPH
                                SendMessage CommandButtonHandle, BCM_SETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
                            Else
                                ImageList_Destroy .hImageListGlyph
                                .hImageListGlyph = CommandButtonDefaultImageListGlyphHandle
                            End If
                        End If
                    End If
                End If
                Me.Refresh
            End If
        End If
        If CommandButtonImageListGlyphHandle <> 0 Then
            ImageList_Destroy CommandButtonImageListGlyphHandle
            CommandButtonImageListGlyphHandle = 0
        End If
        If .hImageListGlyph <> CommandButtonDefaultImageListGlyphHandle Then CommandButtonImageListGlyphHandle = .hImageListGlyph
    End With
    UserControl.PropertyChanged "SplitButtonGlyph"
End Property

Public Property Get Style() As VBRUN.ButtonConstants
    Style = PropStyle
End Property

Public Property Let Style(ByVal Value As VBRUN.ButtonConstants)
    Select Case Value
        Case vbButtonStandard, vbButtonGraphical
            If PropDrawMode <> CmdDrawModeNormal And Value = vbButtonGraphical Then
                If CommandButtonDesignMode = True Then
                    MsgBox "Style must be 0 - Standard when DrawMode is not 0 - Normal", vbCritical + vbOKOnly
                    Exit Property
                Else
                    Err.Raise Number:=383, Description:="Style must be 0 - Standard when DrawMode is not 0 - Normal"
                End If
            End If
            PropStyle = Value
        Case Else
            Err.Raise 380
    End Select
    If CommandButtonHandle <> 0 Then Call ReCreateCommandButton
    UserControl.PropertyChanged "Style"
End Property

Public Property Get DisabledPicture() As IPictureDisp
    Set DisabledPicture = PropDisabledPicture
End Property

Public Property Let DisabledPicture(ByVal Value As IPictureDisp)
    Set Me.DisabledPicture = Value
End Property

Public Property Set DisabledPicture(ByVal Value As IPictureDisp)
    If Value Is Nothing Then
        Set PropDisabledPicture = Nothing
    Else
        Set UserControl.Picture = Value
        Set PropDisabledPicture = UserControl.Picture
        Set UserControl.Picture = Nothing
    End If
    Me.Refresh
    UserControl.PropertyChanged "DisabledPicture"
End Property

Public Property Get DownPicture() As IPictureDisp
    Set DownPicture = PropDownPicture
End Property

Public Property Let DownPicture(ByVal Value As IPictureDisp)
    Set Me.DownPicture = Value
End Property

Public Property Set DownPicture(ByVal Value As IPictureDisp)
    If Value Is Nothing Then
        Set PropDownPicture = Nothing
    Else
        Set UserControl.Picture = Value
        Set PropDownPicture = UserControl.Picture
        Set UserControl.Picture = Nothing
    End If
    Me.Refresh
    UserControl.PropertyChanged "DownPicture"
End Property

Public Property Get UseMaskColor() As Boolean
    UseMaskColor = PropUseMaskColor
End Property

Public Property Let UseMaskColor(ByVal Value As Boolean)
    PropUseMaskColor = Value
    Me.Refresh
    UserControl.PropertyChanged "UseMaskColor"
End Property

Public Property Get MaskColor() As OLE_COLOR
    MaskColor = PropMaskColor
End Property

Public Property Let MaskColor(ByVal Value As OLE_COLOR)
    PropMaskColor = Value
    Me.Refresh
    UserControl.PropertyChanged "MaskColor"
End Property

Public Property Get DrawMode() As CmdDrawModeConstants
    DrawMode = PropDrawMode
End Property

Public Property Let DrawMode(ByVal Value As CmdDrawModeConstants)
    Select Case Value
        Case CmdDrawModeNormal, CmdDrawModeOwnerDraw
            PropDrawMode = Value
        Case Else
            Err.Raise 380
    End Select
    If CommandButtonHandle <> 0 Then Call ReCreateCommandButton
    UserControl.PropertyChanged "DrawMode"
End Property

Private Sub CreateCommandButton()
    If CommandButtonHandle <> 0 Then Exit Sub
    Dim dwStyle As Long, dwExStyle As Long
    dwStyle = WS_CHILD Or WS_VISIBLE Or BS_PUSHBUTTON Or BS_TEXT Or BS_NOTIFY
    If PropDisplayAsDefault = True Then dwStyle = dwStyle Or BS_DEFPUSHBUTTON
    If Me.Appearance = CCAppearanceFlat Then dwStyle = dwStyle Or BS_FLAT
    If PropRightToLeft = True Then dwExStyle = dwExStyle Or WS_EX_RTLREADING
    Select Case PropAlignment
        Case vbLeftJustify
            dwStyle = dwStyle Or BS_LEFT
        Case vbCenter
            dwStyle = dwStyle Or BS_CENTER
        Case vbRightJustify
            dwStyle = dwStyle Or BS_RIGHT
    End Select
    Select Case PropVerticalAlignment
        Case CCVerticalAlignmentTop
            dwStyle = dwStyle Or BS_TOP
        Case CCVerticalAlignmentCenter
            dwStyle = dwStyle Or BS_VCENTER
        Case CCVerticalAlignmentBottom
            dwStyle = dwStyle Or BS_BOTTOM
    End Select
    If PropWordWrap = True Then dwStyle = dwStyle Or BS_MULTILINE
    If PropSplitButton = True Then If ComCtlsSupportLevel() >= 2 Then dwStyle = dwStyle Or BS_SPLITBUTTON
    If PropDrawMode <> CmdDrawModeNormal Then PropStyle = vbButtonStandard
    If PropStyle = vbButtonGraphical Then dwStyle = dwStyle Or BS_OWNERDRAW
    If PropDrawMode = CmdDrawModeOwnerDraw Then dwStyle = dwStyle Or BS_OWNERDRAW
    If (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
        ' According to MSDN:
        ' The BS_OWNERDRAW style cannot be combined with any other button style.
        dwStyle = WS_CHILD Or WS_VISIBLE Or BS_OWNERDRAW
    End If
    CommandButtonHandle = CreateWindowEx(dwExStyle, StrPtr("Button"), 0, dwStyle, 0, 0, UserControl.ScaleWidth, UserControl.ScaleHeight, UserControl.hWnd, 0, App.hInstance, ByVal 0&)
    If CommandButtonHandle <> 0 Then
        Call ComCtlsShowAllUIStates(CommandButtonHandle)
        If ComCtlsSupportLevel() >= 2 Then
            Dim BTNSPLITINFO As BUTTON_SPLITINFO
            With BTNSPLITINFO
                .Mask = BCSIF_GLYPH
                SendMessage CommandButtonHandle, BCM_GETSPLITINFO, 0, ByVal VarPtr(BTNSPLITINFO)
                CommandButtonDefaultImageListGlyphHandle = .hImageListGlyph
            End With
        End If
        Set Me.Font = PropFont
        Me.VisualStyles = PropVisualStyles
        Me.Enabled = UserControl.Enabled
        Me.Caption = PropCaption
        If Not PropPicture Is Nothing Then Set Me.Picture = PropPicture
        Me.SplitButtonAlignment = PropSplitButtonAlignment
        Me.SplitButtonNoSplit = PropSplitButtonNoSplit
        If Not PropSplitButtonGlyph Is Nothing Then Set Me.SplitButtonGlyph = PropSplitButtonGlyph
        If CommandButtonDesignMode = False Then
            Call SubclassAttach(CommandButtonHandle, Me, 1)
            Call SubclassAttach(UserControl.hWnd, Me, 2)
        Else
            Call SubclassAttach(UserControl.hWnd, Me, 3, True)
            Me.Refresh
        End If
    End If
End Sub

Private Sub ReCreateCommandButton()
    If CommandButtonDesignMode = False Then
        Dim Locked As Boolean
        Locked = CBool(LockWindowUpdate(UserControl.hWnd) <> 0)
        Call DestroyCommandButton
        Call CreateCommandButton
        Call UserControl_Resize
        If Not PropImageListControl Is Nothing Then Set Me.ImageList = PropImageListControl
        If Locked = True Then LockWindowUpdate 0
        Me.Refresh
    Else
        Call DestroyCommandButton
        Call CreateCommandButton
        Call UserControl_Resize
        If Not PropImageListName = "(None)" Then Me.ImageList = PropImageListName
    End If
End Sub

Private Sub DestroyCommandButton()
    Call SubclassDetach(UserControl.hWnd, Me)
    If CommandButtonHandle <> 0 Then
        Call SubclassDetach(CommandButtonHandle, Me)
        ShowWindow CommandButtonHandle, SW_HIDE
        SetParent CommandButtonHandle, 0
        DestroyWindow CommandButtonHandle
        CommandButtonHandle = 0
    End If
    If CommandButtonFontHandle <> 0 Then
        DeleteObject CommandButtonFontHandle
        CommandButtonFontHandle = 0
    End If
    If CommandButtonAcceleratorHandle <> 0 Then
        DestroyAcceleratorTable CommandButtonAcceleratorHandle
        CommandButtonAcceleratorHandle = 0
    End If
    If CommandButtonTransparentBrush <> 0 Then
        DeleteObject CommandButtonTransparentBrush
        CommandButtonTransparentBrush = 0
    End If
    CommandButtonImageListHandle = 0
    If CommandButtonImageListGlyphHandle <> 0 Then
        ImageList_Destroy CommandButtonImageListGlyphHandle
        CommandButtonImageListGlyphHandle = 0
    End If
    CommandButtonDefaultImageListGlyphHandle = 0
End Sub

Public Sub Refresh()
    Attribute Refresh.VB_UserMemId = -550
    If CommandButtonTransparentBrush <> 0 Then
        DeleteObject CommandButtonTransparentBrush
        CommandButtonTransparentBrush = 0
    End If
    UserControl.Refresh
    RedrawWindow UserControl.hWnd, 0, 0, RDW_UPDATENOW Or RDW_INVALIDATE Or RDW_ERASE Or RDW_ALLCHILDREN
End Sub

Public Property Get Value() As Boolean
    Attribute Value.VB_UserMemId = 0
    Attribute Value.VB_MemberFlags = "400"
    Value = CommandButtonValue
End Property

Public Property Let Value(ByVal NewValue As Boolean)
    If NewValue = True And CommandButtonValue = False Then
        CommandButtonValue = True
        RaiseEvent Click
        CommandButtonValue = False
    End If
End Property

Public Sub PerformClick()
    If CommandButtonHandle <> 0 And UserControl.Enabled = True Then
        Dim hWnd As Long
        hWnd = GetAncestor(CommandButtonHandle, GA_ROOT)
        If hWnd <> 0 Then SetActiveWindow hWnd
        SetFocusAPI UserControl.hWnd
        SendMessage CommandButtonHandle, BM_CLICK, 0, ByVal 0&
    End If
End Sub

Public Function SetShield(ByVal State As Boolean) As Long
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 2 Then
        If State = True Then
            CommandButtonShield = True
            SetShield = SendMessage(CommandButtonHandle, BCM_SETSHIELD, 0, ByVal 1&)
        Else
            CommandButtonShield = False
            SetShield = SendMessage(CommandButtonHandle, BCM_SETSHIELD, 0, ByVal 0&)
            Set Me.Picture = PropPicture
        End If
    End If
End Function

Public Property Get Pushed() As Boolean
    If CommandButtonHandle <> 0 Then Pushed = CBool((SendMessage(CommandButtonHandle, BM_GETSTATE, 0, ByVal 0&) And BST_PUSHED) = BST_PUSHED)
End Property

Public Property Let Pushed(ByVal Value As Boolean)
    If CommandButtonHandle <> 0 Then SendMessage CommandButtonHandle, BM_SETSTATE, IIf(Value = True, 1, 0), ByVal 0&
End Property

Public Property Get Hot() As Boolean
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 1 Then Hot = CBool((SendMessage(CommandButtonHandle, BM_GETSTATE, 0, ByVal 0&) And BST_HOT) = BST_HOT)
End Property

Public Property Let Hot(ByVal Value As Boolean)
    Err.Raise Number:=383, Description:="Property is read-only"
End Property

Public Property Get DroppedDown() As Boolean
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 2 Then DroppedDown = CBool((SendMessage(CommandButtonHandle, BM_GETSTATE, 0, ByVal 0&) And BST_DROPDOWNPUSHED) = BST_DROPDOWNPUSHED)
End Property

Public Property Let DroppedDown(ByVal Value As Boolean)
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 2 Then SendMessage CommandButtonHandle, BCM_SETDROPDOWNSTATE, IIf(Value = True, 1, 0), ByVal 0&
End Property

Public Sub GetIdealSize(ByRef Width As Single, ByRef Height As Single)
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 1 Then
        Width = 0
        Height = 0
        Dim Size As SIZEAPI
        SendMessage CommandButtonHandle, BCM_GETIDEALSIZE, 0, ByVal VarPtr(Size)
        With UserControl
            Width = .ScaleX(Size.CX, vbPixels, vbContainerSize)
            Height = .ScaleY(Size.CY, vbPixels, vbContainerSize)
        End With
    End If
End Sub

Private Sub SetImageList(ByVal hImageList As Long)
    If CommandButtonHandle <> 0 And ComCtlsSupportLevel() >= 1 Then
        Dim BTNIML As BUTTON_IMAGELIST
        With BTNIML
            .hImageList = hImageList
            If .hImageList = 0 Then .hImageList = BCCL_NOGLYPH
            CommandButtonImageListHandle = hImageList
            If CommandButtonImageListHandle = BCCL_NOGLYPH Then CommandButtonImageListHandle = 0
            If .hImageList <> BCCL_NOGLYPH Then
                Dim dwStyle As Long
                dwStyle = GetWindowLong(CommandButtonHandle, GWL_STYLE)
                If Not (dwStyle And BS_OWNERDRAW) = BS_OWNERDRAW Then
                    If (dwStyle And BS_ICON) = BS_ICON Then dwStyle = dwStyle And Not BS_ICON
                    If (dwStyle And BS_BITMAP) = BS_BITMAP Then dwStyle = dwStyle And Not BS_BITMAP
                    SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_ICON, ByVal 0&
                    SendMessage CommandButtonHandle, BM_SETIMAGE, IMAGE_BITMAP, ByVal 0&
                    SetWindowLong CommandButtonHandle, GWL_STYLE, dwStyle
                End If
            End If
            With .RCMargin
                Select Case PropImageListAlignment
                    Case CmdImageListAlignmentLeft
                        .Left = PropImageListMargin
                    Case CmdImageListAlignmentRight
                        .Right = PropImageListMargin
                    Case CmdImageListAlignmentTop
                        .Top = PropImageListMargin
                    Case CmdImageListAlignmentBottom
                        .Bottom = PropImageListMargin
                End Select
            End With
            .uAlign = PropImageListAlignment
            SendMessage CommandButtonHandle, BCM_SETIMAGELIST, 0, ByVal VarPtr(BTNIML)
            If .hImageList = BCCL_NOGLYPH Then Set Me.Picture = PropPicture
        End With
        Me.Refresh
    End If
End Sub

Private Sub OffsetRect(ByRef RC As RECT, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    With RC
        .Left = .Left + X1
        .Top = .Top + Y1
        .Right = .Right + X2
        .Bottom = .Bottom + Y2
    End With
End Sub

Private Function CoalescePicture(ByVal Picture As IPictureDisp, ByVal DefaultPicture As IPictureDisp) As IPictureDisp
    If Picture Is Nothing Then
        Set CoalescePicture = DefaultPicture
    ElseIf Picture.Handle = 0 Then
        Set CoalescePicture = DefaultPicture
    Else
        Set CoalescePicture = Picture
    End If
End Function

Private Function PropImageListControl() As Object
    If CommandButtonImageListObjectPointer <> 0 Then Set PropImageListControl = PtrToObj(CommandButtonImageListObjectPointer)
End Function

Private Function IWinSubclass_WndProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal dwRefData As Long, ByRef Handled As Boolean) As Long
    Handled = True
    Select Case dwRefData
        Case 1
            IWinSubclass_WndProc = WindowProcControl(hWnd, wMsg, wParam, lParam)
        Case 2
            IWinSubclass_WndProc = WindowProcUserControl(hWnd, wMsg, wParam, lParam)
        Case 3
            IWinSubclass_WndProc = WindowProcUserControlDesignMode(hWnd, wMsg, wParam, lParam)
    End Select
End Function

Private Function WindowProcControl(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Select Case wMsg
        Case WM_SETFOCUS
            If wParam <> UserControl.hWnd Then SetFocusAPI UserControl.hWnd: Exit Function
            Call ActivateIPAO(Me)
        Case WM_KILLFOCUS
            Call DeActivateIPAO(Me)
        Case WM_KEYDOWN, WM_KEYUP, WM_SYSKEYDOWN, WM_SYSKEYUP
            Dim KeyCode As Integer
            KeyCode = wParam And &HFF&
            If wMsg = WM_KEYDOWN Or wMsg = WM_KEYUP Then
                If wMsg = WM_KEYDOWN Then
                    RaiseEvent KeyDown(KeyCode, GetShiftStateFromMsg())
                ElseIf wMsg = WM_KEYUP Then
                    RaiseEvent KeyUp(KeyCode, GetShiftStateFromMsg())
                End If
                CommandButtonCharCodeCache = ComCtlsPeekCharCode(hWnd)
            ElseIf wMsg = WM_SYSKEYDOWN Then
                RaiseEvent KeyDown(KeyCode, GetShiftStateFromMsg())
            ElseIf wMsg = WM_SYSKEYUP Then
                RaiseEvent KeyUp(KeyCode, GetShiftStateFromMsg())
            End If
            wParam = KeyCode
        Case WM_CHAR
            Dim KeyChar As Integer
            If CommandButtonCharCodeCache <> 0 Then
                KeyChar = CUIntToInt(CommandButtonCharCodeCache And &HFFFF&)
                CommandButtonCharCodeCache = 0
            Else
                KeyChar = CUIntToInt(wParam And &HFFFF&)
            End If
            RaiseEvent KeyPress(KeyChar)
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
                    SendMessage hWnd, WM_CHAR, CIntToUInt(AscW(Right$(UTF16, 1))), ByVal lParam
                End If
                WindowProcControl = 0
            End If
            Exit Function
        Case WM_IME_CHAR
            SendMessage hWnd, WM_CHAR, wParam, ByVal lParam
            Exit Function
        Case WM_LBUTTONDOWN
            If GetFocus() <> hWnd Then UCNoSetFocusFwd = True: SetFocusAPI UserControl.hWnd: UCNoSetFocusFwd = False
        Case WM_SETCURSOR
            If LoWord(lParam) = HTCLIENT Then
                If MousePointerID(PropMousePointer) <> 0 Then
                    SetCursor LoadCursor(0, MousePointerID(PropMousePointer))
                    WindowProcControl = 1
                    Exit Function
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
        Case WM_LBUTTONDBLCLK
            If (GetWindowLong(hWnd, GWL_STYLE) And BS_OWNERDRAW) = BS_OWNERDRAW Then
                ' Buttons having the BS_OWNERDRAW style will not respond to double click as normal buttons do.
                ' Thus the default window procedure of the button will be called with WM_LBUTTONDOWN instead of the actual WM_LBUTTONDBLCLK.
                WindowProcControl = SubclassDefault(hWnd, WM_LBUTTONDOWN, wParam, lParam)
                Exit Function
            End If
        Case WM_THEMECHANGED
            #If ImplementThemedGraphical = True Then
                CommandButtonEnabledVisualStyles = EnabledVisualStyles()
            #End If
            If CommandButtonTransparentBrush <> 0 Then
                DeleteObject CommandButtonTransparentBrush
                CommandButtonTransparentBrush = 0
            End If
            InvalidateRect hWnd, ByVal 0&, 1
    End Select
    WindowProcControl = SubclassDefault(hWnd, wMsg, wParam, lParam)
    Select Case wMsg
        Case WM_LBUTTONDOWN, WM_MBUTTONDOWN, WM_RBUTTONDOWN, WM_MOUSEMOVE, WM_LBUTTONUP, WM_MBUTTONUP, WM_RBUTTONUP
            Dim X As Single
            Dim Y As Single
            X = UserControl.ScaleX(Get_X_lParam(lParam), vbPixels, vbTwips)
            Y = UserControl.ScaleY(Get_Y_lParam(lParam), vbPixels, vbTwips)
            Select Case wMsg
                Case WM_LBUTTONDOWN
                    RaiseEvent MouseDown(vbLeftButton, GetShiftStateFromParam(wParam), X, Y)
                Case WM_MBUTTONDOWN
                    RaiseEvent MouseDown(vbMiddleButton, GetShiftStateFromParam(wParam), X, Y)
                Case WM_RBUTTONDOWN
                    RaiseEvent MouseDown(vbRightButton, GetShiftStateFromParam(wParam), X, Y)
                Case WM_MOUSEMOVE
                    If (CommandButtonMouseOver(0) = False And PropStyle = vbButtonGraphical) Or (CommandButtonMouseOver(1) = False And PropMouseTrack = True) Then

#If ImplementThemedGraphical = True Then

                            If CommandButtonMouseOver(0) = False And PropStyle = vbButtonGraphical Then
                                If CommandButtonEnabledVisualStyles = True And PropVisualStyles = True Then
                                    CommandButtonMouseOver(0) = True
                                    InvalidateRect hWnd, ByVal 0&, 0
                                End If
                            End If

#End If

                        If CommandButtonMouseOver(1) = False And PropMouseTrack = True Then
                            CommandButtonMouseOver(1) = True
                            RaiseEvent MouseEnter
                        End If
                        If CommandButtonMouseOver(0) = True Or CommandButtonMouseOver(1) = True Then Call SubclassRequestMouseLeave(hWnd)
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
            End Select
        Case WM_MOUSELEAVE

#If ImplementThemedGraphical = True Then

                If CommandButtonMouseOver(0) = True Then
                    CommandButtonMouseOver(0) = False
                    InvalidateRect hWnd, ByVal 0&, 0
                End If

#End If

            If CommandButtonMouseOver(1) = True Then
                CommandButtonMouseOver(1) = False
                RaiseEvent MouseLeave
            End If
    End Select
End Function

Private Function WindowProcUserControl(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Select Case wMsg
        Case WM_MOVE
            If PropTransparent = True And CommandButtonTransparentBrush <> 0 Then
                DeleteObject CommandButtonTransparentBrush
                CommandButtonTransparentBrush = 0
                If CommandButtonHandle <> 0 Then InvalidateRect CommandButtonHandle, ByVal 0&, 1
            End If
        Case WM_COMMAND
            If lParam = CommandButtonHandle Then
                Select Case HiWord(wParam)
                    Case BN_CLICKED, BN_DOUBLECLICKED
                        CommandButtonValue = True
                        RaiseEvent Click
                        CommandButtonValue = False
                End Select
            End If
        Case WM_NOTIFY
            If lParam = 0 Then Exit Function
            Dim NM As NMHDR
            CopyMemory NM, ByVal lParam, LenB(NM)
            If NM.hWndFrom = CommandButtonHandle Then
                Select Case NM.Code
                    Case BCN_HOTITEMCHANGE
                        Dim NMBCHI As NMBCHOTITEM
                        CopyMemory NMBCHI, ByVal lParam, LenB(NMBCHI)
                        With NMBCHI
                            If (.dwFlags And HICF_MOUSE) = HICF_MOUSE Then
                                If (.dwFlags And HICF_ENTERING) = HICF_ENTERING Or (.dwFlags And HICF_LEAVING) = HICF_LEAVING Then RaiseEvent HotChanged
                            End If
                        End With
                    Case BCN_DROPDOWN
                        RaiseEvent DropDown
                    Case NM_CUSTOMDRAW
                        #If ImplementThemedGraphical = True Then
                        If PropStyle = vbButtonStandard And PropDrawMode = CmdDrawModeNormal And CommandButtonEnabledVisualStyles = True And PropVisualStyles = True And PropUseThemeForeColor = False And ComCtlsSupportLevel() >= 2 And UserControl.ForeColor <> vbButtonText And PropSplitButton = False And PropPicture Is Nothing And CommandButtonImageListHandle = 0 And CommandButtonImageListObjectPointer = 0 And CommandButtonShield = False Then
                            Dim NMCD As NMCUSTOMDRAW
                            CopyMemory NMCD, ByVal lParam, LenB(NMCD)
                            If NMCD.dwDrawStage = CDDS_PREPAINT And (NMCD.uItemState And CDIS_DISABLED) = 0 And NMCD.hDC <> 0 Then
                                Dim hThemeCD As Long
                                hThemeCD = OpenThemeData(CommandButtonHandle, StrPtr("Button"))
                                If hThemeCD <> 0 Then
                                    Dim PBState As Long
                                    If (NMCD.uItemState And CDIS_SELECTED) = CDIS_SELECTED Then
                                        PBState = PBS_PRESSED
                                    ElseIf (NMCD.uItemState And CDIS_HOT) = CDIS_HOT Then
                                        PBState = PBS_HOT
                                    ElseIf (NMCD.uItemState And CDIS_DEFAULT) = CDIS_DEFAULT Or PropDisplayAsDefault = True Then
                                        PBState = PBS_DEFAULTED
                                    Else
                                        PBState = PBS_NORMAL
                                    End If
                                    If IsThemeBackgroundPartiallyTransparent(hThemeCD, BP_PUSHBUTTON, PBState) <> 0 Then DrawThemeParentBackground CommandButtonHandle, NMCD.hDC, NMCD.RC
                                    DrawThemeBackground hThemeCD, NMCD.hDC, BP_PUSHBUTTON, PBState, NMCD.RC, NMCD.RC
                                    Dim ContentRect As RECT, CalcRect As RECT, TextRectCD As RECT
                                    GetThemeBackgroundContentRect hThemeCD, NMCD.hDC, BP_PUSHBUTTON, PBState, NMCD.RC, ContentRect
                                    Dim CaptionText As String, DTFlags As Long, TextH As Long
                                    CaptionText = Me.Caption
                                    If Len(CaptionText) > 0 Then
                                        DTFlags = 0
                                        Select Case PropAlignment
                                            Case vbLeftJustify: DTFlags = DTFlags Or DT_LEFT
                                            Case vbRightJustify: DTFlags = DTFlags Or DT_RIGHT
                                            Case Else: DTFlags = DTFlags Or DT_CENTER
                                        End Select
                                        If PropWordWrap = True Then DTFlags = DTFlags Or DT_WORDBREAK Else DTFlags = DTFlags Or DT_SINGLELINE
                                        If PropRightToLeft = True Then DTFlags = DTFlags Or DT_RTLREADING
                                        If (NMCD.uItemState And CDIS_SHOWKEYBOARDCUES) = 0 Then DTFlags = DTFlags Or DT_HIDEPREFIX
                                        LSet CalcRect = ContentRect
                                        DrawText NMCD.hDC, StrPtr(CaptionText), -1, CalcRect, DTFlags Or DT_CALCRECT
                                        TextH = CalcRect.Bottom - CalcRect.Top
                                        If TextH > ContentRect.Bottom - ContentRect.Top Then TextH = ContentRect.Bottom - ContentRect.Top
                                        LSet TextRectCD = ContentRect
                                        Select Case PropVerticalAlignment
                                            Case CCVerticalAlignmentTop
                                                TextRectCD.Top = ContentRect.Top
                                            Case CCVerticalAlignmentBottom
                                                TextRectCD.Top = ContentRect.Bottom - TextH
                                            Case Else
                                                TextRectCD.Top = ContentRect.Top + ((ContentRect.Bottom - ContentRect.Top - TextH) \ 2)
                                        End Select
                                        If TextRectCD.Top < ContentRect.Top Then TextRectCD.Top = ContentRect.Top
                                        TextRectCD.Bottom = TextRectCD.Top + TextH
                                        If TextRectCD.Bottom > ContentRect.Bottom Then TextRectCD.Bottom = ContentRect.Bottom
                                        Dim DTTOCD As DTTOPTS
                                        DTTOCD.dwSize = LenB(DTTOCD)
                                        DTTOCD.dwFlags = DTT_TEXTCOLOR
                                        DTTOCD.crText = WinColor(UserControl.ForeColor)
                                        DrawThemeTextEx hThemeCD, NMCD.hDC, BP_PUSHBUTTON, PBState, StrPtr(CaptionText), -1, DTFlags, TextRectCD, DTTOCD
                                    End If
                                    If (NMCD.uItemState And CDIS_FOCUS) = CDIS_FOCUS And (NMCD.uItemState And CDIS_SHOWKEYBOARDCUES) = CDIS_SHOWKEYBOARDCUES Then
                                        DrawFocusRect NMCD.hDC, ContentRect
                                    End If
                                    CloseThemeData hThemeCD
                                    WindowProcUserControl = CDRF_SKIPDEFAULT
                                    Exit Function
                                End If
                            End If
                        End If
                        #End If
                End Select
            End If
        Case WM_CTLCOLORSTATIC, WM_CTLCOLORBTN
            WindowProcUserControl = SubclassDefault(hWnd, wMsg, wParam, lParam)
            If PropTransparent = True And CommandButtonDesignMode = False Then
                SetBkMode wParam, 1
                Dim hDCBmp As Long
                Dim hBmp As Long, hBmpOld As Long
                With UserControl
                    If CommandButtonTransparentBrush = 0 And .ScaleWidth > 0 And .ScaleHeight > 0 And .ContainerHwnd <> 0 Then
                        hDCBmp = CreateCompatibleDC(wParam)
                        If hDCBmp <> 0 Then
                            hBmp = CreateCompatibleBitmap(wParam, .ScaleWidth, .ScaleHeight)
                            If hBmp <> 0 Then
                                hBmpOld = SelectObject(hDCBmp, hBmp)
                                Dim WndRect As RECT, P As POINTAPI
                                GetWindowRect .hWnd, WndRect
                                MapWindowPoints HWND_DESKTOP, .ContainerHwnd, WndRect, 2
                                P.X = WndRect.Left
                                P.Y = WndRect.Top
                                SetViewportOrgEx hDCBmp, -P.X, -P.Y, P
                                SendMessage .ContainerHwnd, WM_PAINT, hDCBmp, ByVal 0&
                                SetViewportOrgEx hDCBmp, P.X, P.Y, P
                                CommandButtonTransparentBrush = CreatePatternBrush(hBmp)
                                SelectObject hDCBmp, hBmpOld
                                DeleteObject hBmp
                            End If
                            DeleteDC hDCBmp
                        End If
                    End If
                End With
                If CommandButtonTransparentBrush <> 0 Then WindowProcUserControl = CommandButtonTransparentBrush
            End If
            Exit Function
        Case WM_DRAWITEM
            If lParam = 0 Then Exit Function
            Dim DIS As DRAWITEMSTRUCT
            CopyMemory DIS, ByVal lParam, LenB(DIS)
            If DIS.CtlType = ODT_BUTTON And DIS.hWndItem = CommandButtonHandle Then
                If PropStyle = vbButtonGraphical Then
                    If DIS.hDC = 0 Then WindowProcUserControl = 1: Exit Function
                    Dim Brush As Long, Text As String, TextRect As RECT, TextHeight As Long, OldTextColor As Long
                    Brush = CreateSolidBrush(WinColor(Me.BackColor))
                    Text = Me.Caption
                    Dim ButtonPicture As IPictureDisp, DisabledPictureAvailable As Boolean
                    If (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Then
                        Set ButtonPicture = CoalescePicture(PropDisabledPicture, PropPicture)
                        If Not PropDisabledPicture Is Nothing Then
                            If PropDisabledPicture.Handle <> 0 Then DisabledPictureAvailable = True
                        End If
                    ElseIf (DIS.ItemState And ODS_SELECTED) = ODS_SELECTED Then
                        Set ButtonPicture = CoalescePicture(PropDownPicture, PropPicture)
                    Else
                        Set ButtonPicture = PropPicture
                    End If
                    If Not ButtonPicture Is Nothing Then
                        If ButtonPicture.Handle = 0 Then Set ButtonPicture = Nothing
                    End If

#If ImplementThemedGraphical = True Then

                        Dim Theme As Long
                        If CommandButtonEnabledVisualStyles = True And PropVisualStyles = True Then Theme = OpenThemeData(CommandButtonHandle, StrPtr("Button"))
                        If Theme <> 0 Then
                            Dim ButtonPart As Long, ButtonState As Long
                            ButtonPart = BP_PUSHBUTTON
                            If (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Then
                                ButtonState = PBS_DISABLED
                            ElseIf CommandButtonMouseOver(0) = True And Not (DIS.ItemState And ODS_SELECTED) = ODS_SELECTED Then
                                ButtonState = PBS_HOT
                            ElseIf (DIS.ItemState And ODS_SELECTED) = ODS_SELECTED Then
                                ButtonState = PBS_PRESSED
                            ElseIf (DIS.ItemState And ODS_FOCUS) = ODS_FOCUS Or PropDisplayAsDefault = True Then
                                ButtonState = PBS_DEFAULTED
                            Else
                                ButtonState = PBS_NORMAL
                            End If
                            Dim RgnClip As Long
                            GetThemeBackgroundRegion Theme, DIS.hDC, ButtonPart, ButtonState, DIS.RCItem, RgnClip
                            If RgnClip <> 0 Then ExtSelectClipRgn DIS.hDC, RgnClip, RGN_DIFF
                            If Brush <> 0 Then FillRect DIS.hDC, DIS.RCItem, Brush
                            If IsThemeBackgroundPartiallyTransparent(Theme, ButtonPart, ButtonState) <> 0 Then DrawThemeParentBackground DIS.hWndItem, DIS.hDC, DIS.RCItem
                            If RgnClip <> 0 Then
                                ExtSelectClipRgn DIS.hDC, 0, RGN_COPY
                                DeleteObject RgnClip
                            End If
                            DrawThemeBackground Theme, DIS.hDC, ButtonPart, ButtonState, DIS.RCItem, DIS.RCItem
                            GetThemeBackgroundContentRect Theme, DIS.hDC, ButtonPart, ButtonState, DIS.RCItem, DIS.RCItem
                            If (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Then
                                OldTextColor = SetTextColor(DIS.hDC, WinColor(vbGrayText))
                            Else
                                OldTextColor = SetTextColor(DIS.hDC, WinColor(Me.ForeColor))
                            End If
                            If (DIS.ItemState And ODS_FOCUS) = ODS_FOCUS Then
                                If Not (DIS.ItemState And ODS_NOFOCUSRECT) = ODS_NOFOCUSRECT Then DrawFocusRect DIS.hDC, DIS.RCItem
                            End If
                            If Not Text = vbNullString Then
                                LSet TextRect = DIS.RCItem
                                DrawText DIS.hDC, StrPtr(Text), -1, TextRect, DT_CALCRECT Or DT_WORDBREAK Or CLng(IIf((DIS.ItemState And ODS_NOACCEL) = ODS_NOACCEL, DT_HIDEPREFIX, 0))
                                TextHeight = TextRect.Bottom - TextRect.Top
                                TextRect.Left = DIS.RCItem.Left
                                TextRect.Right = DIS.RCItem.Right
                                If ButtonPicture Is Nothing Then
                                    TextRect.Top = DIS.RCItem.Top + ((DIS.RCItem.Bottom - DIS.RCItem.Top - TextHeight) \ 2)
                                    If TextRect.Top < DIS.RCItem.Top Then TextRect.Top = DIS.RCItem.Top
                                    TextRect.Bottom = TextRect.Top + TextHeight
                                Else
                                    TextRect.Top = DIS.RCItem.Bottom - TextHeight
                                    If TextRect.Top < DIS.RCItem.Top Then TextRect.Top = DIS.RCItem.Top
                                    TextRect.Bottom = DIS.RCItem.Bottom
                                End If
                                If ComCtlsSupportLevel() >= 2 Then
                                    Dim DTTO As DTTOPTS
                                    DTTO.dwSize = LenB(DTTO)
                                    If Not (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Then
                                        DTTO.dwFlags = IIf(PropUseThemeForeColor = True, 0&, DTT_TEXTCOLOR)
                                        DTTO.crText = WinColor(Me.ForeColor)
                                    Else
                                        DTTO.dwFlags = DTT_TEXTCOLOR
                                        DTTO.crText = WinColor(vbGrayText)
                                    End If
                                    DrawThemeTextEx Theme, DIS.hDC, ButtonPart, ButtonState, StrPtr(Text), -1, DT_CENTER Or DT_WORDBREAK Or CLng(IIf((DIS.ItemState And ODS_NOACCEL) = ODS_NOACCEL, DT_HIDEPREFIX, 0)), TextRect, DTTO
                                Else
                                    DrawThemeText Theme, DIS.hDC, ButtonPart, ButtonState, StrPtr(Text), -1, DT_CENTER Or DT_WORDBREAK Or CLng(IIf((DIS.ItemState And ODS_NOACCEL) = ODS_NOACCEL, DT_HIDEPREFIX, 0)), 0, TextRect
                                End If
                                DIS.RCItem.Bottom = TextRect.Top
                                DIS.RCItem.Left = TextRect.Left
                            End If
                            CloseThemeData Theme
                        Else
                            Dim Flags As Long
                            Flags = DFCS_BUTTONPUSH
                            If (DIS.ItemState And ODS_SELECTED) = ODS_SELECTED Then Flags = Flags Or DFCS_PUSHED
                            If (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Then Flags = Flags Or DFCS_INACTIVE
                            If Me.Appearance = CCAppearanceFlat Then Flags = Flags Or DFCS_FLAT
                            If PropDisplayAsDefault = True Then DrawEdge DIS.hDC, DIS.RCItem, BDR_RAISEDOUTER, BF_RECT Or BF_MONO Or BF_ADJUST
                            DrawFrameControl DIS.hDC, DIS.RCItem, DFC_BUTTON, Flags Or DFCS_ADJUSTRECT
                            If Brush <> 0 Then FillRect DIS.hDC, DIS.RCItem, Brush
                            If (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Then
                                OldTextColor = SetTextColor(DIS.hDC, WinColor(vbGrayText))
                            Else
                                OldTextColor = SetTextColor(DIS.hDC, WinColor(Me.ForeColor))
                            End If
                            Call OffsetRect(DIS.RCItem, 1, 1, -1, -1)
                            If (DIS.ItemState And ODS_FOCUS) = ODS_FOCUS Then
                                If Not (DIS.ItemState And ODS_NOFOCUSRECT) = ODS_NOFOCUSRECT Then DrawFocusRect DIS.hDC, DIS.RCItem
                            End If
                            If PropDisplayAsDefault = True Then Call OffsetRect(DIS.RCItem, -1, -1, 1, 1)
                            If Not Text = vbNullString Then
                                Dim OldBkMode As Long
                                OldBkMode = SetBkMode(DIS.hDC, 1)
                                LSet TextRect = DIS.RCItem
                                DrawText DIS.hDC, StrPtr(Text), -1, TextRect, DT_CALCRECT Or DT_WORDBREAK Or CLng(IIf((DIS.ItemState And ODS_NOACCEL) = ODS_NOACCEL, DT_HIDEPREFIX, 0))
                                TextHeight = TextRect.Bottom - TextRect.Top
                                TextRect.Left = DIS.RCItem.Left
                                TextRect.Right = DIS.RCItem.Right
                                If ButtonPicture Is Nothing Then
                                    TextRect.Top = DIS.RCItem.Top + ((DIS.RCItem.Bottom - DIS.RCItem.Top - TextHeight) \ 2)
                                    If TextRect.Top < DIS.RCItem.Top Then TextRect.Top = DIS.RCItem.Top
                                    TextRect.Bottom = TextRect.Top + TextHeight
                                Else
                                    TextRect.Top = DIS.RCItem.Bottom - TextHeight
                                    If TextRect.Top < DIS.RCItem.Top Then TextRect.Top = DIS.RCItem.Top
                                    TextRect.Bottom = DIS.RCItem.Bottom
                                End If
                                If (DIS.ItemState And ODS_SELECTED) = ODS_SELECTED Then Call OffsetRect(TextRect, 1, 1, 1, 1)
                                DrawText DIS.hDC, StrPtr(Text), -1, TextRect, DT_CENTER Or DT_WORDBREAK Or CLng(IIf((DIS.ItemState And ODS_NOACCEL) = ODS_NOACCEL, DT_HIDEPREFIX, 0))
                                DIS.RCItem.Bottom = TextRect.Top
                                DIS.RCItem.Left = TextRect.Left
                                SetBkMode DIS.hDC, OldBkMode
                            End If
                        End If

#Else

                        Dim Flags As Long
                        Flags = DFCS_BUTTONPUSH
                        If (DIS.ItemState And ODS_SELECTED) = ODS_SELECTED Then Flags = Flags Or DFCS_PUSHED
                        If (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Then Flags = Flags Or DFCS_INACTIVE
                        If Me.Appearance = CCAppearanceFlat Then Flags = Flags Or DFCS_FLAT
                        If PropDisplayAsDefault = True Then DrawEdge DIS.hDC, DIS.RCItem, BDR_RAISEDOUTER, BF_RECT Or BF_MONO Or BF_ADJUST
                        DrawFrameControl DIS.hDC, DIS.RCItem, DFC_BUTTON, Flags Or DFCS_ADJUSTRECT
                        If Brush <> 0 Then FillRect DIS.hDC, DIS.RCItem, Brush
                        If (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Then
                            OldTextColor = SetTextColor(DIS.hDC, WinColor(vbGrayText))
                        Else
                            OldTextColor = SetTextColor(DIS.hDC, WinColor(Me.ForeColor))
                        End If
                        Call OffsetRect(DIS.RCItem, 1, 1, -1, -1)
                        If (DIS.ItemState And ODS_FOCUS) = ODS_FOCUS Then
                            If Not (DIS.ItemState And ODS_NOFOCUSRECT) = ODS_NOFOCUSRECT Then DrawFocusRect DIS.hDC, DIS.RCItem
                        End If
                        If PropDisplayAsDefault = True Then Call OffsetRect(DIS.RCItem, -1, -1, 1, 1)
                        If Not Text = vbNullString Then
                            Dim OldBkMode As Long
                            OldBkMode = SetBkMode(DIS.hDC, 1)
                            LSet TextRect = DIS.RCItem
                            DrawText DIS.hDC, StrPtr(Text), -1, TextRect, DT_CALCRECT Or DT_WORDBREAK Or CLng(IIf((DIS.ItemState And ODS_NOACCEL) = ODS_NOACCEL, DT_HIDEPREFIX, 0))
                            TextHeight = TextRect.Bottom - TextRect.Top
                            TextRect.Left = DIS.RCItem.Left
                            TextRect.Right = DIS.RCItem.Right
                            If ButtonPicture Is Nothing Then
                                TextRect.Top = DIS.RCItem.Top + ((DIS.RCItem.Bottom - DIS.RCItem.Top - TextHeight) \ 2)
                                If TextRect.Top < DIS.RCItem.Top Then TextRect.Top = DIS.RCItem.Top
                                TextRect.Bottom = TextRect.Top + TextHeight
                            Else
                                TextRect.Top = DIS.RCItem.Bottom - TextHeight
                                If TextRect.Top < DIS.RCItem.Top Then TextRect.Top = DIS.RCItem.Top
                                TextRect.Bottom = DIS.RCItem.Bottom
                            End If
                            If (DIS.ItemState And ODS_SELECTED) = ODS_SELECTED Then Call OffsetRect(TextRect, 1, 1, 1, 1)
                            DrawText DIS.hDC, StrPtr(Text), -1, TextRect, DT_CENTER Or DT_WORDBREAK Or CLng(IIf((DIS.ItemState And ODS_NOACCEL) = ODS_NOACCEL, DT_HIDEPREFIX, 0))
                            DIS.RCItem.Bottom = TextRect.Top
                            DIS.RCItem.Left = TextRect.Left
                            SetBkMode DIS.hDC, OldBkMode
                        End If

#End If

                    If Not ButtonPicture Is Nothing Then
                        Dim CX As Long, CY As Long, X As Long, Y As Long
                        CX = CHimetricToPixel_X(ButtonPicture.Width)
                        CY = CHimetricToPixel_Y(ButtonPicture.Height)
                        If CX > 0 And CY > 0 Then
                            X = DIS.RCItem.Left + ((DIS.RCItem.Right - DIS.RCItem.Left - CX) / 2)
                            Y = DIS.RCItem.Top + ((DIS.RCItem.Bottom - DIS.RCItem.Top - CY) / 2)
                            If Not (DIS.ItemState And ODS_DISABLED) = ODS_DISABLED Or DisabledPictureAvailable = True Then
                                If ButtonPicture.Type = vbPicTypeBitmap And PropUseMaskColor = True Then
                                    Dim hDC1 As Long, hBmpOld1 As Long
                                    hDC1 = CreateCompatibleDC(DIS.hDC)
                                    If hDC1 <> 0 Then
                                        hBmpOld1 = SelectObject(hDC1, ButtonPicture.Handle)
                                        TransparentBlt DIS.hDC, X, Y, CX, CY, hDC1, 0, 0, CX, CY, WinColor(PropMaskColor)
                                        SelectObject hDC1, hBmpOld1
                                        DeleteDC hDC1
                                    End If
                                Else
                                    With ButtonPicture
                                        .Render DIS.hDC Or 0&, X Or 0&, Y Or 0&, CX Or 0&, CY Or 0&, 0&, .Height, .Width, -.Height, ByVal 0&
                                    End With
                                End If
                            Else
                                If ButtonPicture.Type = vbPicTypeIcon Then
                                    DrawState DIS.hDC, 0, 0, ButtonPicture.Handle, 0, X, Y, CX, CY, DST_ICON Or DSS_DISABLED
                                Else
                                    Dim hImage As Long
                                    hImage = BitmapHandleFromPicture(ButtonPicture, vbWhite)
                                    If hImage <> 0 Then
                                        ' The DrawState API with DSS_DISABLED will draw white as transparent.
                                        ' This will ensure GIF bitmaps or metafiles are better drawn.
                                        DrawState DIS.hDC, 0, 0, hImage, 0, X, Y, CX, CY, DST_BITMAP Or DSS_DISABLED
                                        DeleteObject hImage
                                    End If
                                End If
                            End If
                        End If
                    End If
                    SetTextColor DIS.hDC, OldTextColor
                    If Brush <> 0 Then DeleteObject Brush
                Else
                    With DIS
                        RaiseEvent OwnerDraw(PropDisplayAsDefault, .ItemAction, .ItemState, .hDC, .RCItem.Left, .RCItem.Top, .RCItem.Right, .RCItem.Bottom)
                    End With
                End If
                WindowProcUserControl = 1
                Exit Function
            End If
    End Select
    WindowProcUserControl = SubclassDefault(hWnd, wMsg, wParam, lParam)
    If wMsg = WM_SETFOCUS And UCNoSetFocusFwd = False And CommandButtonHandle <> 0 Then SetFocusAPI CommandButtonHandle
End Function

Private Function WindowProcUserControlDesignMode(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Select Case wMsg
        Case WM_MOVE, WM_CTLCOLORBTN, WM_DRAWITEM
            WindowProcUserControlDesignMode = WindowProcUserControl(hWnd, wMsg, wParam, lParam)
            Exit Function
        Case WM_NOTIFY
            If lParam <> 0 Then
                Dim NM As NMHDR
                CopyMemory NM, ByVal lParam, LenB(NM)
                If NM.Code = NM_CUSTOMDRAW Then
                    WindowProcUserControlDesignMode = WindowProcUserControl(hWnd, wMsg, wParam, lParam)
                    Exit Function
                End If
            End If
    End Select
    WindowProcUserControlDesignMode = SubclassDefault(hWnd, wMsg, wParam, lParam)
End Function
