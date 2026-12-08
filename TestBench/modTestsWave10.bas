Attribute VB_Name = "modTestsWave10"
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As Long, ByVal lpClassName As Long, ByVal nMaxCount As Long) As Long
Private Declare Function LoadIconW Lib "user32" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Private Declare Function CopyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long

Private Const WM_USER As Long = &H400
Private Const WM_SETCURSOR As Long = &H20
Private Const WM_NOTIFY As Long = &H4E
Private Const WM_PAINT As Long = &HF
Private Const WM_MOUSEMOVE As Long = &H200
Private Const TB_BUTTONCOUNT As Long = (WM_USER + 24)
Private Const TB_GETTOOLTIPS As Long = (WM_USER + 35)
Private Const TB_GETBUTTONTEXTW As Long = (WM_USER + 75)
Private Const TTM_GETMAXTIPWIDTH As Long = (WM_USER + 25)
Private Const TBN_FIRST As Long = (-700)
Private Const TBN_GETBUTTONINFOW As Long = (TBN_FIRST - 20)
Private Const TBN_BEGINADJUST As Long = (TBN_FIRST - 3)
Private Const TBN_ENDADJUST As Long = (TBN_FIRST - 4)
Private Const TBN_HOTITEMCHANGE As Long = (TBN_FIRST - 13)
Private Const TBN_DRAGOUT As Long = (TBN_FIRST - 14)
Private Const TBN_GETINFOTIPW As Long = (TBN_FIRST - 19)
Private Const IDC_ARROW As Long = 32512&
Private Const IDI_APPLICATION As Long = 32512&
Private Const IDI_ASTERISK As Long = 32516&

Private Type NMHDR
    hWndFrom As Long
    IDFrom As Long
    Code As Long
End Type

Private Type TBBUTTON
    iBitmap As Long
    IDCommand As Long
    fsState As Byte
    fsStyle As Byte
    bReserved1 As Byte
    bReserved2 As Byte
    dwData As Long
    iString As Long
End Type

Private Type NMTOOLBAR
    hdr As NMHDR
    iItem As Long
    TBB As TBBUTTON
    cchText As Long
    pszText As Long
End Type

Private Type NMTBGETINFOTIP
    hdr As NMHDR
    pszText As Long
    cchTextMax As Long
    iItem As Long
    lParam As Long
End Type

Private Type NMTBHOTITEM
    hdr As NMHDR
    IDOld As Long
    IDNew As Long
    dwFlags As Long
End Type

Public Sub TestSuite_Wave10()
    On Error GoTo ErrHandler
    Dim f As frmWave10
    Dim hIcon1 As Long, hIcon2 As Long, hIcon3 As Long
    Dim hScreenDC As Long, hMemDC As Long, hPaintBmp As Long
    Dim oPic1 As IPictureDisp, oPic2 As IPictureDisp, oPicBig As IPictureDisp
    Dim b1 As TbrButton, b2 As TbrButton, b3 As TbrButton, bSep As TbrButton, bDrop As TbrButton, bWhole As TbrButton
    Dim bDetached As TbrButton, bUnloaded As TbrButton
    Dim m1 As TbrButtonMenu, m2 As TbrButtonMenu, mDetached As TbrButtonMenu, mUnloaded As TbrButtonMenu
    Dim oBtnEnum As TbrButton, objTag As clsTestCollection
    Dim sUni As String, sLong As String, sClass As String, sTip As String
    Dim lngLen As Long, lngErr As Long, lngCount As Long
    Dim sngIdealW As Single, sngIdealH As Single, sngOld As Single
    Dim oFont As StdFont, bHit As TbrButton, bAfter As Boolean
    Dim KeyCode As Integer, Shift As Integer

    LogLine vbNullString
    LogLine "--- Suite 14: Wave 10 Control (ToolBar) ---"

    Set f = New frmWave10
    Load f
    f.Show
    DoEvents

    sUni = "Btn-" & ChrW$(&H3B1) & ChrW$(&H3B2) & ChrW$(&H2713)
    sLong = String$(280, "T") & "-End"

    ' 1. Window & Class Check
    AssertTrue "ToolBar1.hWnd <> 0", (f.ToolBar1.hWnd <> 0)
    AssertTrue "ToolBar1.hWndUserControl <> 0", (f.ToolBar1.hWndUserControl <> 0)
    AssertTrue "ToolBarVert.hWnd <> 0", (f.ToolBarVert.hWnd <> 0)
    sClass = String$(64, vbNullChar)
    lngLen = GetClassNameW(f.ToolBar1.hWnd, StrPtr(sClass), 64)
    If lngLen > 0 Then sClass = Left$(sClass, lngLen) Else sClass = vbNullString
    AssertEqualStr "ToolBar class name", sClass, "ToolbarWindow32"

    ' 2. ImageLists & Size Mismatch Err 380 Fix
    hIcon1 = CopyIcon(LoadIconW(0&, IDI_APPLICATION))
    If hIcon1 <> 0 Then
        Set oPic1 = PictureFromHandle(hIcon1, vbPicTypeIcon)
        If oPic1 Is Nothing Then DestroyIcon hIcon1
    End If
    hIcon2 = CopyIcon(LoadIconW(0&, IDI_ASTERISK))
    If hIcon2 <> 0 Then
        Set oPic2 = PictureFromHandle(hIcon2, vbPicTypeIcon)
        If oPic2 Is Nothing Then DestroyIcon hIcon2
    End If
    hIcon3 = CopyIcon(LoadIconW(0&, IDI_APPLICATION))
    If hIcon3 <> 0 Then
        Set oPicBig = PictureFromHandle(hIcon3, vbPicTypeIcon)
        If oPicBig Is Nothing Then DestroyIcon hIcon3
    End If
    AssertTrue "Wave 10 icon fixtures created", (Not oPic1 Is Nothing And Not oPic2 Is Nothing And Not oPicBig Is Nothing)

    f.ImageList1.ListImages.Add , "ico1", oPic1
    f.ImageList1.ListImages.Add , "ico2", oPic2
    f.ImageList2.ListImages.Add , "ico1", oPic2
    f.ImageListBig.ListImages.Add , "big1", oPicBig

    Set f.ToolBar1.ImageList = f.ImageList1
    Set f.ToolBar1.HotImageList = f.ImageList2
    Set f.ToolBar1.DisabledImageList = f.ImageList2
    Set f.ToolBar1.PressedImageList = f.ImageList2
    AssertTrue "ToolBar1.ImageList attached", (f.ToolBar1.ImageList Is f.ImageList1)
    AssertTrue "ToolBar1.HotImageList attached", (f.ToolBar1.HotImageList Is f.ImageList2)
    AssertTrue "ToolBar1.DisabledImageList attached", (f.ToolBar1.DisabledImageList Is f.ImageList2)

    On Error Resume Next
    Err.Clear
    Set f.ToolBar1.HotImageList = f.ImageListBig
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "HotImageList size mismatch raises Err 380", lngErr, 380&

    On Error Resume Next
    Err.Clear
    f.ToolBar1.DisabledImageList = "ImageListBig"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "DisabledImageList by name size mismatch raises Err 380", lngErr, 380&

    ' 3. Atomic Add validation & rollback
    AssertEqualLong "Initial Buttons.Count = 0", f.ToolBar1.Buttons.Count, 0&

    On Error Resume Next
    Err.Clear
    f.ToolBar1.Buttons.Add 2, "badIdx", "X"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Buttons.Add out-of-bounds Index Err 35600", lngErr, 35600&
    AssertEqualLong "Buttons.Count stays 0", f.ToolBar1.Buttons.Count, 0&

    On Error Resume Next
    Err.Clear
    f.ToolBar1.Buttons.Add , "badStyle", "X", 99
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Buttons.Add invalid Style Err 380", lngErr, 380&
    AssertEqualLong "Buttons.Count stays 0 after Style rollback", f.ToolBar1.Buttons.Count, 0&
    AssertEqualLong "Native TB_BUTTONCOUNT stays 0 after rollback", SendMessageW(f.ToolBar1.hWnd, TB_BUTTONCOUNT, 0&, 0&), 0&

    ' 4. Add all button styles + Duplicate Key atomic rollback
    Set b1 = f.ToolBar1.Buttons.Add(, "k1", "&" & sUni, TbrButtonStyleDefault, 1)
    Set b2 = f.ToolBar1.Buttons.Add(, "k2", "Check2", TbrButtonStyleCheck, "ico2")
    Set bSep = f.ToolBar1.Buttons.Add(, "kSep", "", TbrButtonStyleSeparator)
    Set b3 = f.ToolBar1.Buttons.Add(, "k3", "Group&3", TbrButtonStyleCheckGroup, 1)
    Set bDrop = f.ToolBar1.Buttons.Add(, "kDrop", "Drop", TbrButtonStyleDropDown, 2)
    Set bWhole = f.ToolBar1.Buttons.Add(, "kWhole", "Whole", TbrButtonStyleWholeDropDown, 1)

    AssertEqualLong "Buttons.Count = 6", f.ToolBar1.Buttons.Count, 6&
    AssertEqualLong "Native TB_BUTTONCOUNT = 6", SendMessageW(f.ToolBar1.hWnd, TB_BUTTONCOUNT, 0&, 0&), 6&
    AssertTrue "b1.IsAttached = True", b1.IsAttached
    AssertEqualLong "b1.Index = 1", b1.Index, 1&
    AssertEqualStr "b1.Caption Unicode", b1.Caption, "&" & sUni
    AssertEqualLong "b2.ImageIndex = 2", b2.ImageIndex, 2&
    AssertEqualLong "bSep.Style = Separator", bSep.Style, CLng(TbrButtonStyleSeparator)
    AssertEqualLong "bDrop.Style = DropDown", bDrop.Style, CLng(TbrButtonStyleDropDown)
    AssertEqualLong "bWhole.Style = WholeDropDown", bWhole.Style, CLng(TbrButtonStyleWholeDropDown)

    On Error Resume Next
    Err.Clear
    f.ToolBar1.Buttons.Add , "k1", "Dup"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Buttons.Add duplicate Key Err 457", lngErr, 457&
    AssertEqualLong "Buttons.Count stays 6 after dup key", f.ToolBar1.Buttons.Count, 6&
    AssertEqualLong "Native TB_BUTTONCOUNT stays 6 after dup key", SendMessageW(f.ToolBar1.hWnd, TB_BUTTONCOUNT, 0&, 0&), 6&

    ' Enumeration (For Each)
    lngCount = 0
    For Each oBtnEnum In f.ToolBar1.Buttons
        lngCount = lngCount + 1
    Next oBtnEnum
    AssertEqualLong "Buttons For Each count = 6", lngCount, 6&

    ' 5. Writable TbrButton.Key & Exists & Case-only & Clear
    AssertTrue "Buttons.Exists('k2')", f.ToolBar1.Buttons.Exists("k2")
    b2.Key = "K2" ' case-only rename
    AssertEqualStr "b2.Key case-only rename", b2.Key, "K2"
    b2.Key = "k2Renamed"
    AssertEqualStr "b2.Key renamed", b2.Key, "k2Renamed"
    AssertTrue "Lookup by new key works", (f.ToolBar1.Buttons("k2Renamed") Is b2)
    AssertTrue "Old key no longer exists", (Not f.ToolBar1.Buttons.Exists("k2"))

    On Error Resume Next
    Err.Clear
    b2.Key = "k1"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "b2.Key duplicate Err 457", lngErr, 457&
    AssertEqualStr "b2.Key preserved after dup error", b2.Key, "k2Renamed"
    AssertEqualLong "b2.Index preserved after dup error", b2.Index, 2&

    b2.Key = vbNullString
    AssertEqualStr "b2.Key cleared to empty", b2.Key, vbNullString
    b2.Key = "k2"
    AssertTrue "b2.Key restored to k2", (f.ToolBar1.Buttons("k2") Is b2)

    ' 6. Circular Tag Err 35700 + Valid Object Tag + Button Properties
    Set objTag = New clsTestCollection
    On Error Resume Next
    Err.Clear
    Set b1.Tag = f.ToolBar1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "TbrButton.Tag ToolBar circular ref Err 35700", lngErr, 35700&

    On Error Resume Next
    Err.Clear
    Set b1.Tag = f.ToolBar1.object
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "TbrButton.Tag internal ToolBar object circular ref Err 35700", lngErr, 35700&

    Set b1.Tag = objTag
    AssertTrue "TbrButton.Tag valid object stored", (b1.Tag Is objTag)
    b2.Tag = "scalar-" & sUni
    AssertEqualStr "TbrButton.Tag scalar stored", CStr(b2.Tag), "scalar-" & sUni

    b1.ToolTipText = "Tip-" & sUni
    b1.Description = "Desc-" & sUni
    b1.ForeColor = vbBlue
    b1.Enabled = False
    AssertTrue "b1.Enabled = False", (b1.Enabled = False)
    b1.Enabled = True
    AssertTrue "b1.Enabled = True", (b1.Enabled = True)

    b1.Visible = False
    AssertTrue "b1.Visible = False", (b1.Visible = False)
    b1.Visible = True
    AssertTrue "b1.Visible = True", (b1.Visible = True)

    b2.Value = TbrButtonValuePressed
    AssertEqualLong "b2.Value = Pressed", b2.Value, CLng(TbrButtonValuePressed)
    b2.Value = TbrButtonValueUnpressed
    AssertEqualLong "b2.Value = Unpressed", b2.Value, CLng(TbrButtonValueUnpressed)

    On Error Resume Next
    Err.Clear
    b2.Value = 99
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "TbrButton.Value invalid Err 380", lngErr, 380&

    b1.MixedState = True
    AssertTrue "b1.MixedState = True", (b1.MixedState = True)
    b1.MixedState = False

    b1.HighLighted = True
    AssertTrue "b1.HighLighted = True", (b1.HighLighted = True)

    b1.NoImage = True
    AssertTrue "b1.NoImage = True", (b1.NoImage = True)
    b1.NoImage = False
    AssertTrue "b1.NoImage = False", (b1.NoImage = False)

    b1.NoPrefix = True
    AssertTrue "b1.NoPrefix = True", (b1.NoPrefix = True)
    b1.NoPrefix = False

    b1.AutoSize = True
    AssertTrue "b1.AutoSize = True", (b1.AutoSize = True)
    b1.AutoSize = False
    b1.CustomWidth = f.ScaleX(60, vbPixels, vbTwips)
    AssertTrue "b1.CustomWidth >= 50px", (f.ScaleX(b1.CustomWidth, vbTwips, vbPixels) >= 50)

    AssertTrue "b1.Width > 0 and b1.Height > 0", (b1.Width > 0 And b1.Height > 0)
    AssertTrue "b2.Left > b1.Left", (b2.Left > b1.Left)
    AssertTrue "b1.Top >= 0", (b1.Top >= 0)

    b1.Hot = True
    AssertTrue "b1.Hot = True", (b1.Hot = True)
    AssertTrue "ToolBar1.HotItem Is b1", (f.ToolBar1.HotItem Is b1)
    Set f.ToolBar1.HotItem = Nothing
    AssertTrue "ToolBar1.HotItem Is Nothing after clear", (f.ToolBar1.HotItem Is Nothing)

    ' 7. TbrButtonMenus & TbrButtonMenu
    Set m1 = bDrop.ButtonMenus.Add(, "m1", "Menu 1 " & sUni)
    Set m2 = bDrop.ButtonMenus.Add(, "m2", "Menu 2")
    AssertEqualLong "ButtonMenus.Count = 2", bDrop.ButtonMenus.Count, 2&
    AssertTrue "m1.IsAttached = True", m1.IsAttached
    AssertTrue "m1.Parent Is bDrop", (m1.Parent Is bDrop)

    m1.Key = "M1"
    AssertEqualStr "m1.Key case-only", m1.Key, "M1"
    m1.Key = "m1New"
    AssertTrue "Lookup m1New works", (bDrop.ButtonMenus("m1New") Is m1)
    On Error Resume Next
    Err.Clear
    m1.Key = "m2"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "m1.Key duplicate Err 457", lngErr, 457&
    AssertEqualStr "m1.Key preserved", m1.Key, "m1New"
    m1.Key = "m1"

    On Error Resume Next
    Err.Clear
    Set m1.Tag = f.ToolBar1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "TbrButtonMenu.Tag circular Err 35700", lngErr, 35700&
    Set m1.Tag = objTag
    AssertTrue "TbrButtonMenu.Tag valid object", (m1.Tag Is objTag)

    m1.Enabled = False
    m1.Visible = False
    m1.Checked = True
    m2.Separator = True
    AssertTrue "m1 flags persisted", (m1.Enabled = False And m1.Visible = False And m1.Checked = True And m2.Separator = True)

    ' 8. ReCreateToolBar preserves HighLighted, Object Tags, ButtonMenus
    f.ToolBar1.TextAlignment = TbrTextAlignRight
    f.ToolBar1.TextAlignment = TbrTextAlignBottom
    Set b1 = f.ToolBar1.Buttons("k1")
    Set b2 = f.ToolBar1.Buttons("k2")
    Set bDrop = f.ToolBar1.Buttons("kDrop")
    AssertTrue "ReCreateToolBar preserved HighLighted", (b1.HighLighted = True)
    AssertTrue "ReCreateToolBar preserved Button Object Tag", (b1.Tag Is objTag)
    AssertEqualLong "ReCreateToolBar preserved ButtonMenus.Count", bDrop.ButtonMenus.Count, 2&
    AssertTrue "ReCreateToolBar preserved ButtonMenu Object Tag", (bDrop.ButtonMenus("m1").Tag Is objTag)

    ' 9. Mnemonics, ContainerKeyDown, HitTest, InsertMark, IdealSize
    AssertTrue "FindMnemonic finds k1 by &B mnemonic", (f.ToolBar1.FindMnemonic(AscW("B")) Is b1)
    AssertTrue "FindMnemonic no match returns Nothing", (f.ToolBar1.FindMnemonic(AscW("Z")) Is Nothing)

    f.TbrButtonClickCount = 0
    f.TbrLastButtonKey = vbNullString
    KeyCode = 0 ' Buttons with no mnemonic (Accel = 0) must never falsely match KeyCode = 0
    Shift = vbAltMask
    AssertTrue "ContainerKeyDown ignores Accel=0 false match", (f.ToolBar1.ContainerKeyDown(KeyCode, Shift) Is Nothing)

    KeyCode = Asc("B") ' &"Btn-..."
    Shift = vbAltMask
    Set bHit = f.ToolBar1.ContainerKeyDown(KeyCode, Shift)
    AssertTrue "ContainerKeyDown triggered k1", (bHit Is b1 And KeyCode = 0 And f.TbrButtonClickCount = 1 And f.TbrLastButtonKey = "k1")

    Set bHit = f.ToolBar1.HitTest(b1.Left + b1.Width / 2, b1.Top + b1.Height / 2)
    AssertTrue "HitTest inside b1 returns b1", (bHit Is b1)
    Set f.ToolBar1.InsertMark(True) = b2
    bAfter = False
    Set bHit = f.ToolBar1.InsertMark(bAfter)
    AssertTrue "InsertMark round-trips (b2, After=True)", (bHit Is b2 And bAfter = True)
    Set f.ToolBar1.InsertMark = Nothing
    AssertTrue "InsertMark cleared", (f.ToolBar1.InsertMark Is Nothing)
    Set bHit = f.ToolBar1.HitTestInsertMark(b2.Left + b2.Width / 2, b2.Top + b2.Height / 2, bAfter)
    AssertTrue "HitTestInsertMark returned button", (Not bHit Is Nothing)

    f.ToolBar1.GetIdealSize sngIdealW, sngIdealH
    AssertTrue "GetIdealSize W > 0 and H > 0", (sngIdealW > 0 And sngIdealH > 0)
    AssertTrue "ImageWidth = 16px and ImageHeight = 16px", (CLng(f.ScaleX(f.ToolBar1.ImageWidth, vbTwips, vbPixels)) = 16 And CLng(f.ScaleY(f.ToolBar1.ImageHeight, vbTwips, vbPixels)) = 16)

    ' 10. Orientation, Divider, MaxTextRows, Styles
    f.ToolBarVert.Buttons.Add , "v1", "V1"
    f.ToolBarVert.Buttons.Add , "v2", "V2"
    AssertEqualLong "ToolBarVert.Orientation = Vertical", f.ToolBarVert.Orientation, CLng(TbrOrientationVertical)
    AssertTrue "ToolBarVert.Height > ToolBarVert.Width", (f.ToolBarVert.Height > f.ToolBarVert.Width)

    f.ToolBar1.Divider = False
    f.ToolBar1.Divider = True
    f.ToolBar1.Wrappable = False
    f.ToolBar1.Wrappable = True
    f.ToolBar1.AllowCustomize = False
    f.ToolBar1.AllowCustomize = True
    f.ToolBar1.AltDrag = True
    f.ToolBar1.HideClippedButtons = True
    f.ToolBar1.AnchorHot = True
    AssertTrue "AnchorHot = True", (f.ToolBar1.AnchorHot = True)
    f.ToolBar1.AnchorHot = False
    f.ToolBar1.MaxTextRows = 2
    AssertEqualLong "MaxTextRows = 2", f.ToolBar1.MaxTextRows, 2&
    f.ToolBar1.MaxTextRows = 1
    f.ToolBar1.TextAlignment = TbrTextAlignRight
    On Error Resume Next
    Err.Clear
    f.ToolBar1.MaxTextRows = 2
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "MaxTextRows > 1 when TextAlignRight Err 383", lngErr, 383&
    f.ToolBar1.TextAlignment = TbrTextAlignBottom

    f.ToolBar1.BackColor = vbButtonFace
    f.ToolBar1.HotTracking = True
    f.ToolBar1.Transparent = True
    f.ToolBar1.Refresh
    f.ToolBar1.Transparent = False
    f.ToolBar1.HotTracking = False
    Set oFont = New StdFont
    oFont.Name = "Tahoma"
    oFont.Size = 9
    Set f.ToolBar1.Font = oFont
    AssertEqualStr "Font.Name updated", f.ToolBar1.Font.Name, "Tahoma"

    ' 11. Synthetic WM_NOTIFY & WM_PAINT wParam safety
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, 0&
    AssertTrue "WM_NOTIFY lParam=0 safe", True

    Set b1 = f.ToolBar1.Buttons("k1")
    Set b2 = f.ToolBar1.Buttons("k2")
    Set bDrop = f.ToolBar1.Buttons("kDrop")

    Dim tTipBuf As String, tTip As NMTBGETINFOTIP
    tTipBuf = String$(64, vbNullChar)
    tTip.hdr.hWndFrom = f.ToolBar1.hWnd
    tTip.hdr.Code = TBN_GETINFOTIPW
    tTip.iItem = b1.ID
    tTip.lParam = ObjPtr(b1)
    tTip.pszText = StrPtr(tTipBuf)
    tTip.cchTextMax = 64
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(tTip)
    AssertTrue "TBN_GETINFOTIPW copied Unicode tooltip", (InStr(1, tTipBuf, "Tip-" & sUni) > 0)

    Dim intEmpty As Integer
    intEmpty = 12345
    tTip.iItem = b2.ID
    tTip.lParam = ObjPtr(b2)
    tTip.pszText = VarPtr(intEmpty)
    tTip.cchTextMax = 1
    b2.ToolTipText = vbNullString
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(tTip)
    AssertEqualLong "TBN_GETINFOTIPW empty tip NUL writes 2-byte zero safely", CLng(intEmpty), 0&

    Dim nmHot As NMTBHOTITEM
    f.TbrButtonHotCount = 0
    nmHot.hdr.hWndFrom = f.ToolBar1.hWnd
    nmHot.hdr.Code = TBN_HOTITEMCHANGE
    nmHot.IDNew = b1.ID
    nmHot.IDOld = 999999
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmHot)
    AssertEqualLong "TBN_HOTITEMCHANGE fired once & skipped invalid ID", f.TbrButtonHotCount, 1&

    Dim nmDrag As NMTOOLBAR
    f.TbrButtonDragCount = 0
    nmDrag.hdr.hWndFrom = f.ToolBar1.hWnd
    nmDrag.hdr.Code = TBN_DRAGOUT
    nmDrag.iItem = b1.ID
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmDrag)
    nmDrag.iItem = 999999
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmDrag)
    AssertEqualLong "TBN_DRAGOUT fired once & skipped invalid ID", f.TbrButtonDragCount, 1&

    Dim nmBegin As NMHDR, sDescBuf As String, nmGetBtn As NMTOOLBAR
    f.TbrBeginCustCount = 0
    f.TbrEndCustCount = 0
    nmBegin.hWndFrom = f.ToolBar1.hWnd
    nmBegin.Code = TBN_BEGINADJUST
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmBegin)
    sDescBuf = String$(64, vbNullChar)
    nmGetBtn.hdr.hWndFrom = f.ToolBar1.hWnd
    nmGetBtn.hdr.Code = TBN_GETBUTTONINFOW
    nmGetBtn.iItem = 0
    nmGetBtn.pszText = StrPtr(sDescBuf)
    nmGetBtn.cchText = 64
    AssertEqualLong "TBN_GETBUTTONINFOW returns 1", SendMessageW(f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmGetBtn)), 1&
    AssertTrue "TBN_GETBUTTONINFOW copied description", (InStr(1, sDescBuf, "Desc-" & sUni) > 0)
    nmBegin.Code = TBN_ENDADJUST
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmBegin)
    AssertTrue "Begin/EndCustomization fired", (f.TbrBeginCustCount = 1 And f.TbrEndCustCount = 1)

    hScreenDC = GetDC(0&)
    If hScreenDC <> 0 Then
        hMemDC = CreateCompatibleDC(hScreenDC)
        hPaintBmp = CreateCompatibleBitmap(hScreenDC, 64, 32)
        ReleaseDC 0&, hScreenDC
        If hMemDC <> 0 And hPaintBmp <> 0 Then
            Dim hOldBmp As Long
            hOldBmp = SelectObject(hMemDC, hPaintBmp)
            SendMessageW f.ToolBar1.hWnd, WM_PAINT, hMemDC, 0&
            SelectObject hMemDC, hOldBmp
        End If
        If hPaintBmp <> 0 Then DeleteObject hPaintBmp
        If hMemDC <> 0 Then DeleteDC hMemDC
    End If
    AssertTrue "WM_PAINT with wParam=hMemDC safe", True

    ' 12. Detachment on Remove / Clear & Form Unload
    Set mDetached = bDrop.ButtonMenus("m1")
    bDrop.ButtonMenus.Remove "m1"
    AssertTrue "mDetached.IsAttached = False after Remove", (Not mDetached.IsAttached)
    AssertTrue "mDetached.Parent Is Nothing after Remove", (mDetached.Parent Is Nothing)

    Set bDetached = f.ToolBar1.Buttons("kDrop")
    Set mDetached = bDrop.ButtonMenus(1)
    f.ToolBar1.Buttons.Remove "kDrop"
    AssertTrue "bDetached.IsAttached = False after Remove", (Not bDetached.IsAttached)
    AssertTrue "mDetached.IsAttached = False after parent button Remove", (Not mDetached.IsAttached)

    Set bUnloaded = f.ToolBar1.Buttons("k1")
    Set bDrop = f.ToolBar1.Buttons.Add(, "kDropTemp", "DropTemp", TbrButtonStyleDropDown)
    Set mUnloaded = bDrop.ButtonMenus.Add(, "mTemp", "Temp")

    ' 13. Wave A6b deep-audit regressions
    ' (a) TbrButton.Tag and TbrButtonMenu.Tag Nothing/self-cycle/collection guards
    Set b1.Tag = Nothing
    AssertTrue "Set TbrButton.Tag = Nothing succeeds", (b1.Tag Is Nothing)
    On Error Resume Next
    Err.Clear
    Set b1.Tag = b1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Self-referential Set TbrButton.Tag = b1 raises Err 35700", lngErr, 35700&
    On Error Resume Next
    Err.Clear
    Set b1.Tag = f.ToolBar1.Buttons
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Set TbrButton.Tag = Buttons raises Err 35700", lngErr, 35700&

    Set mUnloaded.Tag = Nothing
    AssertTrue "Set TbrButtonMenu.Tag = Nothing succeeds", (mUnloaded.Tag Is Nothing)
    On Error Resume Next
    Err.Clear
    Set mUnloaded.Tag = mUnloaded
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Self-referential Set TbrButtonMenu.Tag = m raises Err 35700", lngErr, 35700&
    On Error Resume Next
    Err.Clear
    Set mUnloaded.Tag = bDrop
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Set TbrButtonMenu.Tag = Parent raises Err 35700", lngErr, 35700&
    On Error Resume Next
    Err.Clear
    Set mUnloaded.Tag = bDrop.ButtonMenus
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Set TbrButtonMenu.Tag = ButtonMenus raises Err 35700", lngErr, 35700&
    On Error Resume Next
    Err.Clear
    Set mUnloaded.Tag = f.ToolBar1.Buttons
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Set TbrButtonMenu.Tag = Buttons raises Err 35700", lngErr, 35700&

    ' (b) WM_SETCURSOR custom with empty StdPicture keeps cursor non-zero
    f.ToolBar1.MousePointer = 99
    Set f.ToolBar1.MouseIcon = New StdPicture
    SetCursor LoadCursorW(0&, IDC_ARROW)
    SendMessageW f.ToolBar1.hWnd, WM_SETCURSOR, f.ToolBar1.hWnd, 1&
    AssertTrue "ToolBar WM_SETCURSOR custom empty MouseIcon keeps GetCursor <> 0", (GetCursor() <> 0)
    f.ToolBar1.MousePointer = 0
    Set f.ToolBar1.MouseIcon = Nothing

    ' (c) Tooltip init on ReCreateToolBar & cleanup on ShowTips=False -> ReCreateToolBar, plus ToolBarMouseOver reset
    Dim hTip As Long
    f.ToolBar1.ShowTips = True
    hTip = SendMessageW(f.ToolBar1.hWnd, TB_GETTOOLTIPS, 0&, 0&)
    AssertTrue "ShowTips=True has active tooltip HWND", (hTip <> 0 And IsWindow(hTip) <> 0)
    AssertTrue "Tooltip initialized with TTM_GETMAXTIPWIDTH > 0", (SendMessageW(hTip, TTM_GETMAXTIPWIDTH, 0&, 0&) > 0)
    f.TbrMouseEnterCount = 0
    SendMessageW f.ToolBar1.hWnd, WM_MOUSEMOVE, 0&, 0&
    AssertEqualLong "WM_MOUSEMOVE fires MouseEnter before ReCreate", f.TbrMouseEnterCount, 1&
    f.ToolBar1.ShowTips = False
    f.ToolBar1.TextAlignment = TbrTextAlignRight
    AssertEqualLong "Orphaned tooltip HWND destroyed after ShowTips=False + ReCreate", IsWindow(hTip), 0&
    SendMessageW f.ToolBar1.hWnd, WM_MOUSEMOVE, 0&, 0&
    AssertEqualLong "WM_MOUSEMOVE fires MouseEnter again after ReCreate", f.TbrMouseEnterCount, 2&
    f.ToolBar1.TextAlignment = TbrTextAlignBottom
    f.ToolBar1.ShowTips = True

    ' (d) UserControl_Resize vertical non-wrappable toolbar measures all buttons
    Dim vBtn1 As TbrButton, vBtn2 As TbrButton
    f.ToolBarVert.Buttons.Clear
    Set vBtn1 = f.ToolBarVert.Buttons.Add(, "vSep", , TbrButtonStyleSeparator)
    Set vBtn2 = f.ToolBarVert.Buttons.Add(, "vWide", "Wide")
    vBtn2.CustomWidth = 900!
    vBtn1.Visible = False
    f.ToolBarVert.Wrappable = False
    AssertTrue "Vertical Wrappable=False toolbar stays non-zero and fits widest visible button", (f.ToolBarVert.Width > 0 And f.ToolBarVert.Width >= vBtn2.Width)

    ' (e) ContainerKeyDown ignores hidden button & hidden toolbar
    Dim bAccel As TbrButton
    Set bAccel = f.ToolBar1.Buttons.Add(, "kAccel", "&Accel")
    bAccel.Visible = False
    AssertTrue "ContainerKeyDown ignores hidden button", (f.ToolBar1.ContainerKeyDown(Asc("A"), vbAltMask) Is Nothing)
    bAccel.Visible = True
    f.ToolBar1.Visible = False
    AssertTrue "ContainerKeyDown ignores hidden ToolBar", (f.ToolBar1.ContainerKeyDown(Asc("A"), vbAltMask) Is Nothing)
    f.ToolBar1.Visible = True
    f.ToolBar1.Buttons.Remove "kAccel"

    ' (f) FButtonStyle preserves NoImage, handles Separator caption transition, validates invalid style
    Dim bSty As TbrButton, txtLen As Long, txtBuf As String
    Set bSty = f.ToolBar1.Buttons.Add(, "kSty", "KeepCap")
    bSty.NoImage = True
    bSty.Style = TbrButtonStyleCheck
    AssertTrue "FButtonStyle preserves NoImage=True across style change", (bSty.NoImage = True)
    bSty.Style = TbrButtonStyleSeparator
    AssertTrue "Switching to Separator clears native button text", (SendMessageW(f.ToolBar1.hWnd, TB_GETBUTTONTEXTW, bSty.ID, 0&) <= 0)
    bSty.Style = TbrButtonStyleDefault
    txtLen = SendMessageW(f.ToolBar1.hWnd, TB_GETBUTTONTEXTW, bSty.ID, 0&)
    If txtLen > 0 Then
        txtBuf = String$(txtLen, vbNullChar) & vbNullChar
        SendMessageW f.ToolBar1.hWnd, TB_GETBUTTONTEXTW, bSty.ID, StrPtr(txtBuf)
        txtBuf = Left$(txtBuf, txtLen)
    Else
        txtBuf = vbNullString
    End If
    AssertEqualStr "Switching from Separator back to Default restores caption", txtBuf, "KeepCap"
    On Error Resume Next
    Err.Clear
    bSty.Style = 99
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Invalid FButtonStyle raises Err 380", lngErr, 380&

    ' (g) FButtonCustomWidth overflow raises Err 380 (not Err 6)
    On Error Resume Next
    Err.Clear
    bSty.CustomWidth = 1000000!
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "FButtonCustomWidth overflow raises Err 380", lngErr, 380&

    ' (h) FButtonImage on Separator during customization does not overwrite iBitmap width
    Dim bSepCust As TbrButton, nmCustBtn As NMTOOLBAR, idxSep As Long, origSepBitmap As Long
    Set bSepCust = f.ToolBar1.Buttons.Add(, "kSepCust", , TbrButtonStyleSeparator)
    idxSep = bSepCust.Position - 1
    nmBegin.hWndFrom = f.ToolBar1.hWnd
    nmBegin.Code = TBN_BEGINADJUST
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmBegin)
    nmCustBtn.hdr.hWndFrom = f.ToolBar1.hWnd
    nmCustBtn.hdr.Code = TBN_GETBUTTONINFOW
    nmCustBtn.iItem = idxSep
    nmCustBtn.pszText = StrPtr(sDescBuf)
    nmCustBtn.cchText = 64
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmCustBtn)
    origSepBitmap = nmCustBtn.TBB.iBitmap
    bSepCust.Image = 2
    nmCustBtn.TBB.iBitmap = -99
    AssertEqualLong "TBN_GETBUTTONINFOW separator after Image=2 returns 1", SendMessageW(f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmCustBtn)), 1&
    AssertEqualLong "Separator iBitmap unchanged in customization cache", nmCustBtn.TBB.iBitmap, origSepBitmap
    nmBegin.Code = TBN_ENDADJUST
    SendMessageW f.ToolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmBegin)

    Dim origTbTrans As Boolean, origTbLeft As Single
    origTbTrans = f.ToolBar1.Transparent
    f.ToolBar1.Transparent = True
    f.ToolBar1.Refresh
    DoEvents
    If f.ToolBar1.Align = vbAlignNone Then
        origTbLeft = f.ToolBar1.Left
        f.ToolBar1.Left = origTbLeft + 120
        f.ToolBar1.Refresh
        DoEvents
        f.ToolBar1.Left = origTbLeft
    Else
        SendMessageW f.ToolBar1.hWndUserControl, &H3&, 0&, 0&
        f.ToolBar1.Refresh
        DoEvents
    End If
    AssertTrue "ToolBar Transparent WM_MOVE clean", (f.ToolBar1.hWnd <> 0)
    f.ToolBar1.Transparent = origTbTrans

    Dim colBtns As TbrButtons, colMenus As TbrButtonMenus
    Set colBtns = f.ToolBar1.Buttons
    Set colMenus = bDrop.ButtonMenus

    Unload f
    Set f = Nothing

    AssertEqualLong "Detached TbrButtons.Count = 0 after Unload", colBtns.Count, 0&
    AssertEqualLong "Detached TbrButtonMenus.Count = 0 after Unload", colMenus.Count, 0&
    On Error Resume Next
    Err.Clear
    colBtns.Add
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Detached TbrButtons.Add raises Err 91", lngErr, 91&
    Set colBtns = Nothing
    Set colMenus = Nothing

    AssertTrue "bUnloaded.IsAttached = False after form unload", (Not bUnloaded.IsAttached)
    AssertTrue "mUnloaded.IsAttached = False after form unload", (Not mUnloaded.IsAttached)
    bUnloaded.Enabled = False
    bUnloaded.Caption = "SafeDetached"
    bUnloaded.Key = "IgnoreDetached"
    mUnloaded.Key = "IgnoreMenu"
    AssertTrue "Detached TbrButton/TbrButtonMenu writes safe", (bUnloaded.Caption = "SafeDetached" And mUnloaded.Parent Is Nothing)
    Set bUnloaded = Nothing
    Set mUnloaded = Nothing
    Set objTag = Nothing
    Exit Sub

ErrHandler:
    RecordSuiteError "TestSuite_Wave10", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then Unload f
End Sub
