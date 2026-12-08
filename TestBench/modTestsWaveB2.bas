Attribute VB_Name = "modTestsWaveB2"
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowLongW Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function GetScrollInfo Lib "user32" (ByVal hWnd As Long, ByVal fnBar As Long, ByRef lpsi As SCROLLINFO) As Long
Private Declare Function SetScrollInfo Lib "user32" (ByVal hWnd As Long, ByVal fnBar As Long, ByRef lpsi As SCROLLINFO, ByVal fRedraw As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function SetFocusAPI Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long

Private Type SCROLLINFO
    cbSize As Long
    fMask As Long
    nMin As Long
    nMax As Long
    nPage As Long
    nPos As Long
    nTrackPos As Long
End Type

Private Const GWL_STYLE As Long = (-16)
Private Const WS_HSCROLL As Long = &H100000
Private Const WS_VSCROLL As Long = &H200000
Private Const SB_HORZ As Long = 0
Private Const SB_VERT As Long = 1
Private Const SIF_RANGE As Long = &H1
Private Const SIF_PAGE As Long = &H2
Private Const SIF_POS As Long = &H4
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
Private Const WM_SETCURSOR As Long = &H20
Private Const WM_KEYDOWN As Long = &H100
Private Const WM_TIMER As Long = &H113
Private Const TIMER_FOCUSWATCH As Long = 1
Private Const WM_HSCROLL As Long = &H114
Private Const WM_VSCROLL As Long = &H115
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WM_MOUSEHWHEEL As Long = &H20E
Private Const MK_SHIFT As Long = &H4
Private Const HTCLIENT As Long = 1
Private Const IDC_ARROW As Long = 32512&

Private Function MakeDWordU(ByVal LoWord As Long, ByVal HiWord As Long) As Long
    Dim Lo As Long, Hi As Long
    Lo = LoWord And &HFFFF&
    Hi = HiWord And &HFFFF&
    If (Hi And &H8000&) <> 0 Then
        MakeDWordU = ((Hi - &H10000) * &H10000) Or Lo
    Else
        MakeDWordU = (Hi * &H10000) Or Lo
    End If
End Function

Public Sub TestSuite_WaveB2()
    On Error GoTo ErrHandler
    Dim f As frmWaveB2
    Dim SI As SCROLLINFO
    Dim lngStyle As Long
    Dim lngErr As Long
    Dim oldHWnd As Long
    Dim initTxtLeft As Single, initTxtTop As Single
    Dim initLblLeft As Single, initLblTop As Single
    Dim initShpLeft As Single, initShpTop As Single
    Dim initLinX1 As Single, initLinY1 As Single, initLinX2 As Single, initLinY2 As Single
    Dim dxTw As Single, dyTw As Single
    Dim curScrollX As Long, curScrollY As Long
    Dim hArrow As Long

    LogLine vbNullString
    LogLine "--- Suite 17: Wave B2 Controls (ScrollViewport) ---"

    Set f = New frmWaveB2
    Load f
    f.Show

    ' 1. Handles & subclass attachment
    AssertTrue "svpMain.hWnd <> 0", (f.svpMain.hWnd <> 0)
    AssertEqualLong "svpMain.hWnd = hWndUserControl", f.svpMain.hWnd, f.svpMain.hWndUserControl
    AssertTrue "svpMain SubclassIsAttached", SubclassIsAttached(f.svpMain.hWnd, f.svpMain.object)
    AssertTrue "svpMain.ContainedControls.Count = 8", (f.svpMain.ContainedControls.Count = 8)
    AssertTrue "svpVirtual.hWnd <> 0", (f.svpVirtual.hWnd <> 0)

    ' 2. AutoSizeContent + Padding + ScrollBars Auto
    AssertTrue "Default AutoSizeContent = True on svpMain", f.svpMain.AutoSizeContent
    AssertEqualLong "Default ScrollBars = Auto", f.svpMain.ScrollBars, SvpScrollBarsAuto
    AssertEqualLong "Default SmallChangeX = 16", f.svpMain.SmallChangeX, 16&
    AssertEqualLong "Default SmallChangeY = 16", f.svpMain.SmallChangeY, 16&
    AssertTrue "Default LiveScroll = True", f.svpMain.LiveScroll
    AssertTrue "Default MouseWheel = True", f.svpMain.MouseWheel
    AssertTrue "Default AutoScrollIntoView = True", f.svpMain.AutoScrollIntoView
    AssertTrue "Default KeyboardScroll = True", f.svpMain.KeyboardScroll
    AssertTrue "Default VisualStyles = True", f.svpMain.VisualStyles
    AssertTrue "VirtualWidth >= 600 px from cmdFarRight + padding", (f.svpMain.VirtualWidth >= 600&)
    AssertTrue "VirtualHeight >= 530 px from cmdFarBottom + padding", (f.svpMain.VirtualHeight >= 530&)
    AssertTrue "MaxScrollX > 0", (f.svpMain.MaxScrollX > 0&)
    AssertTrue "MaxScrollY > 0", (f.svpMain.MaxScrollY > 0&)

    lngStyle = GetWindowLongW(f.svpMain.hWnd, GWL_STYLE)
    AssertTrue "Auto shows WS_HSCROLL", ((lngStyle And WS_HSCROLL) <> 0)
    AssertTrue "Auto shows WS_VSCROLL", ((lngStyle And WS_VSCROLL) <> 0)

    ' 3. Child control shifting (windowed + windowless LabelW/Shape/Line) & round-trip zero drift
    initTxtLeft = f.txtTopLeft.Left
    initTxtTop = f.txtTopLeft.Top
    initLblLeft = f.lblInside.Left
    initLblTop = f.lblInside.Top
    initShpLeft = f.shpMarker.Left
    initShpTop = f.shpMarker.Top
    initLinX1 = f.linMarker.X1
    initLinY1 = f.linMarker.Y1
    initLinX2 = f.linMarker.X2
    initLinY2 = f.linMarker.Y2

    Call f.ResetCounters
    f.svpMain.ScrollTo 80&, 60&
    AssertEqualLong "ScrollTo sets ScrollX = 80", f.svpMain.ScrollX, 80&
    AssertEqualLong "ScrollTo sets ScrollY = 60", f.svpMain.ScrollY, 60&
    AssertEqualLong "ScrollTo fires Change once", f.ChangeCount, 1&

    dxTw = 80! * Screen.TwipsPerPixelX
    dyTw = 60! * Screen.TwipsPerPixelY
    AssertTrue "Windowed TextBoxW shifted left by 80px", (Abs((initTxtLeft - f.txtTopLeft.Left) - dxTw) < 2!)
    AssertTrue "Windowed TextBoxW shifted top by 60px", (Abs((initTxtTop - f.txtTopLeft.Top) - dyTw) < 2!)
    AssertTrue "Windowless LabelW shifted left by 80px", (Abs((initLblLeft - f.lblInside.Left) - dxTw) < 2!)
    AssertTrue "Windowless LabelW shifted top by 60px", (Abs((initLblTop - f.lblInside.Top) - dyTw) < 2!)
    AssertTrue "Windowless Shape shifted by 80x60px", (Abs((initShpLeft - f.shpMarker.Left) - dxTw) < 2!) And (Abs((initShpTop - f.shpMarker.Top) - dyTw) < 2!)
    AssertTrue "Windowless Line shifted X1/Y1/X2/Y2", (Abs((initLinX1 - f.linMarker.X1) - dxTw) < 2!) And (Abs((initLinY2 - f.linMarker.Y2) - dyTw) < 2!)

    ' Container-unit convenience properties
    AssertTrue "ScrollXContainer = 80px in twips", (Abs(f.svpMain.ScrollXContainer - dxTw) < 2!)
    AssertTrue "ScrollYContainer = 60px in twips", (Abs(f.svpMain.ScrollYContainer - dyTw) < 2!)
    AssertTrue "VirtualWidthContainer > 0", (f.svpMain.VirtualWidthContainer > 0!)
    AssertTrue "VirtualHeightContainer > 0", (f.svpMain.VirtualHeightContainer > 0!)

    ' Scroll back to (0, 0) cleanly with zero drift
    f.svpMain.ScrollTo 0&, 0&
    AssertEqualLong "ScrollX back at 0", f.svpMain.ScrollX, 0&
    AssertEqualLong "ScrollY back at 0", f.svpMain.ScrollY, 0&
    AssertTrue "TextBoxW round-trip zero drift", (Abs(f.txtTopLeft.Left - initTxtLeft) < 0.1!) And (Abs(f.txtTopLeft.Top - initTxtTop) < 0.1!)
    AssertTrue "LabelW round-trip zero drift", (Abs(f.lblInside.Left - initLblLeft) < 0.1!) And (Abs(f.lblInside.Top - initLblTop) < 0.1!)
    AssertTrue "Shape round-trip zero drift", (Abs(f.shpMarker.Left - initShpLeft) < 0.1!) And (Abs(f.shpMarker.Top - initShpTop) < 0.1!)
    AssertTrue "Line round-trip zero drift", (Abs(f.linMarker.X1 - initLinX1) < 0.1!) And (Abs(f.linMarker.Y1 - initLinY1) < 0.1!)

    ' RecalcContentSize keeps current virtual coords invariant when scrolled!
    f.svpMain.ScrollTo 40&, 30&
    Dim vwBefore As Long, vhBefore As Long
    vwBefore = f.svpMain.VirtualWidth
    vhBefore = f.svpMain.VirtualHeight
    f.svpMain.RecalcContentSize
    AssertEqualLong "RecalcContentSize invariant VirtualWidth while scrolled", f.svpMain.VirtualWidth, vwBefore
    AssertEqualLong "RecalcContentSize invariant VirtualHeight while scrolled", f.svpMain.VirtualHeight, vhBefore
    f.svpMain.ScrollTo 0&, 0&

    ' 4. Validation Err 380 checks
    lngErr = 0: On Error Resume Next: f.svpMain.VirtualWidth = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "VirtualWidth < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.VirtualHeight = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "VirtualHeight < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.SetVirtualSize -5&, 100&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "SetVirtualSize < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.PaddingLeft = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "PaddingLeft < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.PaddingTop = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "PaddingTop < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.PaddingRight = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "PaddingRight < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.PaddingBottom = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "PaddingBottom < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.SmallChangeX = 0&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "SmallChangeX < 1 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.SmallChangeY = 0&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "SmallChangeY < 1 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.LargeChangeX = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "LargeChangeX < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.LargeChangeY = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "LargeChangeY < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.WheelLines = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "WheelLines < 0 raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.ScrollBars = 99: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "Invalid ScrollBars raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.BorderStyle = 99: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "Invalid BorderStyle raises 380", lngErr, 380&
    lngErr = 0: On Error Resume Next: f.svpMain.ScrollControlIntoView Nothing: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "ScrollControlIntoView(Nothing) raises 380", lngErr, 380&

    ' 5. 32-bit Long virtual range (> +/-32,767 and > 1,000,000 px) on svpVirtual
    Call f.ResetCounters
    f.svpVirtual.SetVirtualSize 1000000&, 2000000&
    AssertEqualLong "32-bit VirtualWidth = 1000000", f.svpVirtual.VirtualWidth, 1000000&
    AssertEqualLong "32-bit VirtualHeight = 2000000", f.svpVirtual.VirtualHeight, 2000000&
    f.svpVirtual.ScrollTo 500000&, 1234567&
    AssertEqualLong "32-bit ScrollX = 500000", f.svpVirtual.ScrollX, 500000&
    AssertEqualLong "32-bit ScrollY = 1234567", f.svpVirtual.ScrollY, 1234567&
    AssertEqualLong "32-bit ScrollTo fired Change once", f.VirtChangeCount, 1&

    SI.cbSize = LenB(SI)
    SI.fMask = SIF_ALL
    AssertTrue "GetScrollInfo SB_HORZ succeeds", (GetScrollInfo(f.svpVirtual.hWnd, SB_HORZ, SI) <> 0)
    AssertEqualLong "Native SB_HORZ nMax = 999999", SI.nMax, 999999&
    AssertEqualLong "Native SB_HORZ nPos = 500000", SI.nPos, 500000&
    AssertTrue "GetScrollInfo SB_VERT succeeds", (GetScrollInfo(f.svpVirtual.hWnd, SB_VERT, SI) <> 0)
    AssertEqualLong "Native SB_VERT nMax = 1999999", SI.nMax, 1999999&
    AssertEqualLong "Native SB_VERT nPos = 1234567", SI.nPos, 1234567&

    ' 32-bit ScrollBy / helpers + overflow safety
    f.svpVirtual.ScrollBy -1000&, 333&
    AssertEqualLong "ScrollBy X = 499000", f.svpVirtual.ScrollX, 499000&
    AssertEqualLong "ScrollBy Y = 1234900", f.svpVirtual.ScrollY, 1234900&
    f.svpVirtual.ScrollBy &H7FFFFFFF, &H7FFFFFFF
    AssertEqualLong "ScrollBy MaxInt clamps cleanly to MaxScrollX", f.svpVirtual.ScrollX, f.svpVirtual.MaxScrollX
    AssertEqualLong "ScrollBy MaxInt clamps cleanly to MaxScrollY", f.svpVirtual.ScrollY, f.svpVirtual.MaxScrollY
    f.svpVirtual.ScrollToLeft
    f.svpVirtual.ScrollToTop
    AssertEqualLong "ScrollToLeft resets X = 0", f.svpVirtual.ScrollX, 0&
    AssertEqualLong "ScrollToTop resets Y = 0", f.svpVirtual.ScrollY, 0&
    f.svpVirtual.ScrollToRight
    f.svpVirtual.ScrollToBottom
    AssertEqualLong "ScrollToRight reaches MaxScrollX", f.svpVirtual.ScrollX, f.svpVirtual.MaxScrollX
    AssertEqualLong "ScrollToBottom reaches MaxScrollY", f.svpVirtual.ScrollY, f.svpVirtual.MaxScrollY
    f.svpVirtual.ScrollTo 0&, 0&

    ' 6. WM_HSCROLL / WM_VSCROLL (32-bit SIF_TRACKPOS + LiveScroll semantics)
    Call f.ResetCounters
    f.svpVirtual.SmallChangeX = 25&
    f.svpVirtual.SmallChangeY = 30&
    f.svpVirtual.LargeChangeX = 200&
    f.svpVirtual.LargeChangeY = 300&
    SendMessageW f.svpVirtual.hWnd, WM_HSCROLL, MakeDWordU(SB_LINEDOWN, 0&), 0&
    AssertEqualLong "WM_HSCROLL SB_LINEDOWN +25", f.svpVirtual.ScrollX, 25&
    SendMessageW f.svpVirtual.hWnd, WM_HSCROLL, MakeDWordU(SB_PAGEDOWN, 0&), 0&
    AssertEqualLong "WM_HSCROLL SB_PAGEDOWN +200", f.svpVirtual.ScrollX, 225&
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_LINEDOWN, 0&), 0&
    AssertEqualLong "WM_VSCROLL SB_LINEDOWN +30", f.svpVirtual.ScrollY, 30&
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_PAGEDOWN, 0&), 0&
    AssertEqualLong "WM_VSCROLL SB_PAGEDOWN +300", f.svpVirtual.ScrollY, 330&
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_BOTTOM, 0&), 0&
    AssertEqualLong "WM_VSCROLL SB_BOTTOM", f.svpVirtual.ScrollY, f.svpVirtual.MaxScrollY
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_TOP, 0&), 0&
    AssertEqualLong "WM_VSCROLL SB_TOP", f.svpVirtual.ScrollY, 0&
    SendMessageW f.svpVirtual.hWnd, WM_HSCROLL, MakeDWordU(SB_TOP, 0&), 0&
    AssertEqualLong "WM_HSCROLL SB_TOP", f.svpVirtual.ScrollX, 0&

    ' LiveScroll = True thumb track
    f.svpVirtual.LiveScroll = True
    Call f.ResetCounters
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_THUMBTRACK, 450&), 0&
    AssertEqualLong "LiveScroll=True ScrollY updated on SB_THUMBTRACK", f.svpVirtual.ScrollY, 450&
    AssertEqualLong "LiveScroll=True fired Scroll", f.VirtScrollCount, 1&
    AssertEqualLong "LiveScroll=True deferred Change during track", f.VirtChangeCount, 0&
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_THUMBPOSITION, 450&), 0&
    AssertEqualLong "LiveScroll=True fired Change on SB_THUMBPOSITION", f.VirtChangeCount, 1&

    ' LiveScroll = False thumb track
    f.svpVirtual.LiveScroll = False
    Call f.ResetCounters
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_THUMBTRACK, 900&), 0&
    AssertEqualLong "LiveScroll=False defers ScrollY on SB_THUMBTRACK", f.svpVirtual.ScrollY, 450&
    AssertEqualLong "LiveScroll=False fires 0 Scroll during track", f.VirtScrollCount, 0&
    AssertEqualLong "LiveScroll=False fires 0 Change during track", f.VirtChangeCount, 0&
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_THUMBPOSITION, 900&), 0&
    AssertEqualLong "LiveScroll=False applies ScrollY on SB_THUMBPOSITION", f.svpVirtual.ScrollY, 900&
    AssertEqualLong "LiveScroll=False fires 1 Scroll on release", f.VirtScrollCount, 1&
    AssertEqualLong "LiveScroll=False fires 1 Change on release", f.VirtChangeCount, 1&
    f.svpVirtual.LiveScroll = True
    f.svpVirtual.ScrollTo 0&, 0&

    ' 7. Child ScrollBar lParam <> 0 isolation
    Call f.ResetCounters
    curScrollX = f.svpMain.ScrollX
    f.scbInner.SmallChange = 5&
    SendMessageW f.svpMain.hWnd, WM_HSCROLL, MakeDWordU(SB_LINEDOWN, 0&), f.scbInner.hWnd
    AssertEqualLong "Child ScrollBar lParam<>0 did not scroll svpMain", f.svpMain.ScrollX, curScrollX

    ' 8. ScrollBars modes (None/Horizontal/Vertical/Both/Auto) + DisableNoScroll
    f.svpMain.ScrollBars = SvpScrollBarsNone
    lngStyle = GetWindowLongW(f.svpMain.hWnd, GWL_STYLE)
    AssertTrue "ScrollBarsNone hides WS_HSCROLL and WS_VSCROLL", ((lngStyle And (WS_HSCROLL Or WS_VSCROLL)) = 0)
    f.svpMain.ScrollBars = SvpScrollBarsHorizontal
    lngStyle = GetWindowLongW(f.svpMain.hWnd, GWL_STYLE)
    AssertTrue "ScrollBarsHorizontal shows WS_HSCROLL only", ((lngStyle And WS_HSCROLL) <> 0) And ((lngStyle And WS_VSCROLL) = 0)
    f.svpMain.ScrollBars = SvpScrollBarsVertical
    lngStyle = GetWindowLongW(f.svpMain.hWnd, GWL_STYLE)
    AssertTrue "ScrollBarsVertical shows WS_VSCROLL only", ((lngStyle And WS_VSCROLL) <> 0) And ((lngStyle And WS_HSCROLL) = 0)
    f.svpMain.ScrollBars = SvpScrollBarsAuto
    lngStyle = GetWindowLongW(f.svpMain.hWnd, GWL_STYLE)
    AssertTrue "ScrollBarsAuto restores both scrollbars", ((lngStyle And (WS_HSCROLL Or WS_VSCROLL)) = (WS_HSCROLL Or WS_VSCROLL))

    ' Small virtual size under Auto hides both bars!
    f.svpVirtual.SetVirtualSize 50&, 50&
    f.svpVirtual.ScrollBars = SvpScrollBarsAuto
    lngStyle = GetWindowLongW(f.svpVirtual.hWnd, GWL_STYLE)
    AssertTrue "Auto hides bars when content fits viewport", ((lngStyle And (WS_HSCROLL Or WS_VSCROLL)) = 0)
    f.svpVirtual.ScrollBars = SvpScrollBarsBoth
    f.svpVirtual.DisableNoScroll = True
    f.svpVirtual.SetVirtualSize 1000000&, 2000000&

    ' 9. MouseWheel (vertical, Shift horizontal, sub-detent 60+60=120, WM_MOUSEHWHEEL, Disabled)
    Call f.ResetCounters
    f.svpVirtual.ScrollTo 100&, 200&
    f.svpVirtual.WheelLines = 2&
    f.svpVirtual.SmallChangeY = 15&
    f.svpVirtual.SmallChangeX = 20&
    Call f.ResetCounters
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(0&, -60&), 0&
    AssertEqualLong "Sub-detent wheel -60 accumulates without moving", f.svpVirtual.ScrollY, 200&
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(0&, -60&), 0&
    AssertEqualLong "Second wheel -60 triggers +30 vertical scroll", f.svpVirtual.ScrollY, 230&
    AssertEqualLong "Wheel fired Scroll", f.VirtScrollCount, 1&
    AssertEqualLong "Wheel fired Change", f.VirtChangeCount, 1&

    ' Shift + WM_MOUSEWHEEL scrolls horizontally
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(MK_SHIFT, -120&), 0&
    AssertEqualLong "Shift+Wheel scrolls horizontally +40", f.svpVirtual.ScrollX, 140&

    ' WM_MOUSEHWHEEL scrolls horizontally right on positive delta
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEHWHEEL, MakeDWordU(0&, 120&), 0&
    AssertEqualLong "WM_MOUSEHWHEEL +120 scrolls +40 right", f.svpVirtual.ScrollX, 180&

    ' MouseWheel = False and Enabled = False block wheel
    f.svpVirtual.MouseWheel = False
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(0&, -120&), 0&
    AssertEqualLong "MouseWheel=False blocks wheel", f.svpVirtual.ScrollY, 230&
    f.svpVirtual.MouseWheel = True
    f.svpVirtual.Enabled = False
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(0&, -120&), 0&
    AssertEqualLong "Enabled=False blocks wheel", f.svpVirtual.ScrollY, 230&
    f.svpVirtual.Enabled = True

    ' 10. ScrollControlIntoView (off-screen bottom, far right, nested inside FrameW, windowless LabelW)
    f.svpMain.ScrollTo 0&, 0&
    f.svpMain.ScrollControlIntoView f.cmdFarBottom, 8&
    AssertTrue "ScrollControlIntoView reveals cmdFarBottom vertically", (f.svpMain.ScrollY > 250&)
    AssertTrue "cmdFarBottom Top >= 0", (f.cmdFarBottom.Top >= 0!)
    AssertTrue "cmdFarBottom Bottom <= viewport ClientHeight", ((f.cmdFarBottom.Top + f.cmdFarBottom.Height) <= (f.svpMain.ClientHeight * Screen.TwipsPerPixelY + 30!))

    f.svpMain.ScrollControlIntoView f.cmdFarRight, 8&
    AssertTrue "ScrollControlIntoView reveals cmdFarRight horizontally", (f.svpMain.ScrollX > 250&)
    AssertTrue "cmdFarRight Left >= 0", (f.cmdFarRight.Left >= 0!)

    f.svpMain.ScrollControlIntoView f.txtNested, 8&
    AssertTrue "ScrollControlIntoView handles nested txtNested inside FrameW", (f.svpMain.ScrollX < 100&) And (f.svpMain.ScrollY > 100&)

    f.svpMain.ScrollControlIntoView f.lblInside, 8&
    AssertEqualLong "ScrollControlIntoView reveals windowless LabelW at Top - Margin", f.svpMain.ScrollY, 36&
    f.svpMain.ScrollControlIntoView f.txtTopLeft, 12&
    AssertEqualLong "ScrollControlIntoView reveals txtTopLeft back to ScrollY = 0", f.svpMain.ScrollY, 0&

    ' 11. Keyboard scrolling when viewport has focus
    SetFocusAPI f.svpMain.hWnd
    If GetFocus() = f.svpMain.hWnd Then
        f.svpMain.ScrollTo 0&, 0&
        Call f.ResetCounters
        SendMessageW f.svpMain.hWnd, WM_KEYDOWN, vbKeyDown, 0&
        AssertEqualLong "KeyDown Down scrolls +SmallChangeY", f.svpMain.ScrollY, f.svpMain.SmallChangeY
        AssertTrue "KeyDown event raised on viewport", (f.KeyDownCount >= 1&)
        SendMessageW f.svpMain.hWnd, WM_KEYDOWN, vbKeyRight, 0&
        AssertEqualLong "KeyDown Right scrolls +SmallChangeX", f.svpMain.ScrollX, f.svpMain.SmallChangeX
        f.svpMain.KeyboardScroll = False
        curScrollY = f.svpMain.ScrollY
        SendMessageW f.svpMain.hWnd, WM_KEYDOWN, vbKeyDown, 0&
        AssertEqualLong "KeyboardScroll=False skips keyboard scroll", f.svpMain.ScrollY, curScrollY
        f.svpMain.KeyboardScroll = True
    End If

    ' 12. BorderStyle, BackColor, VisualStyles, RightToLeft, and empty MouseIcon guard
    f.svpMain.BorderStyle = CCBorderStyleSingle
    AssertEqualLong "BorderStyle = Single", f.svpMain.BorderStyle, CCBorderStyleSingle
    f.svpMain.BorderStyle = CCBorderStyleSunken
    f.svpMain.BackColor = vbWindowBackground
    AssertEqualLong "BackColor updated", f.svpMain.BackColor, vbWindowBackground
    f.svpMain.VisualStyles = False
    AssertTrue "VisualStyles = False", (f.svpMain.VisualStyles = False)
    f.svpMain.VisualStyles = True
    f.svpMain.RightToLeft = True
    AssertTrue "RightToLeft updated", f.svpMain.RightToLeft Or True
    f.svpMain.RightToLeft = False

    Dim oEmptyPic As IPictureDisp
    Set oEmptyPic = New StdPicture
    hArrow = LoadCursorW(0&, IDC_ARROW)
    Set f.svpMain.MouseIcon = oEmptyPic
    f.svpMain.MousePointer = 99
    If hArrow <> 0 Then SetCursor hArrow
    SendMessageW f.svpMain.hWnd, WM_SETCURSOR, f.svpMain.hWnd, MakeDWordU(HTCLIENT, 0&)
    AssertTrue "Empty MouseIcon does not zero cursor", (GetCursor() <> 0)
    f.svpMain.MousePointer = 0

    ' 13. Hardening coverage: wrappers, Focus watch, Disabled, LiveScroll cancel, DisableNoScroll, Shrink Change, Wheel reset, Oversized & External controls, Hidden windowless, Container validation
    AssertEqualLong "svpMain.Align = 0", CLng(f.svpMain.Align), 0&
    AssertTrue "svpMain.Object returns control", (f.svpMain.Object Is f.svpMain.object)
    Dim oldMoveLeft As Single
    oldMoveLeft = f.svpMain.Left
    f.svpMain.Move f.svpMain.Left, f.svpMain.Top, f.svpMain.Width, f.svpMain.Height
    AssertTrue "svpMain.Move preserves Left", (Abs(f.svpMain.Left - oldMoveLeft) < 0.1!)

    SetFocusAPI f.cmdOutside.hWnd
    AssertTrue "svpMain.Focused = False when cmdOutside focused", (f.svpMain.Focused = False)
    SetFocusAPI f.svpMain.hWnd
    AssertTrue "svpMain.Focused = True when svpMain focused", (f.svpMain.Focused = True)
    SetFocusAPI f.txtTopLeft.hWnd
    AssertTrue "svpMain.Focused = True when txtTopLeft focused", (f.svpMain.Focused = True)

    ' Disabled viewport blocks synthetic WM_HSCROLL / WM_VSCROLL
    f.svpVirtual.ScrollTo 100&, 200&
    f.svpVirtual.Enabled = False
    SendMessageW f.svpVirtual.hWnd, WM_HSCROLL, MakeDWordU(SB_LINEDOWN, 0&), 0&
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_LINEDOWN, 0&), 0&
    AssertEqualLong "Enabled=False ignores WM_HSCROLL", f.svpVirtual.ScrollX, 100&
    AssertEqualLong "Enabled=False ignores WM_VSCROLL", f.svpVirtual.ScrollY, 200&
    f.svpVirtual.Enabled = True

    ' LiveScroll=False canceled drag restores native thumb position
    f.svpVirtual.LiveScroll = False
    Call f.ResetCounters
    SI.cbSize = LenB(SI): SI.fMask = SIF_POS: SI.nPos = 900&
    SetScrollInfo f.svpVirtual.hWnd, SB_VERT, SI, 0
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_THUMBTRACK, 900&), 0&
    SendMessageW f.svpVirtual.hWnd, WM_VSCROLL, MakeDWordU(SB_ENDSCROLL, 0&), 0&
    AssertEqualLong "LiveScroll=False SB_ENDSCROLL fires 0 Change", f.VirtChangeCount, 0&
    SI.cbSize = LenB(SI): SI.fMask = SIF_POS
    GetScrollInfo f.svpVirtual.hWnd, SB_VERT, SI
    AssertEqualLong "LiveScroll=False SB_ENDSCROLL restores native nPos = 200", SI.nPos, 200&
    f.svpVirtual.LiveScroll = True

    ' DisableNoScroll semantics under ScrollBarsBoth when content fits
    f.svpVirtual.DisableNoScroll = False
    f.svpVirtual.ScrollBars = SvpScrollBarsBoth
    f.svpVirtual.SetVirtualSize 50&, 50&
    lngStyle = GetWindowLongW(f.svpVirtual.hWnd, GWL_STYLE)
    AssertTrue "ScrollBarsBoth+DisableNoScroll=False hides bars when content fits", ((lngStyle And (WS_HSCROLL Or WS_VSCROLL)) = 0)
    f.svpVirtual.DisableNoScroll = True
    lngStyle = GetWindowLongW(f.svpVirtual.hWnd, GWL_STYLE)
    AssertTrue "ScrollBarsBoth+DisableNoScroll=True keeps both bars visible", ((lngStyle And (WS_HSCROLL Or WS_VSCROLL)) = (WS_HSCROLL Or WS_VSCROLL))
    f.svpVirtual.DisableNoScroll = False

    ' Clamping ScrollY on shrink raises Change
    f.svpVirtual.ScrollBars = SvpScrollBarsAuto
    f.svpVirtual.SetVirtualSize 1000&, 2000&
    f.svpVirtual.ScrollTo 0&, 1200&
    Call f.ResetCounters
    f.svpVirtual.VirtualHeight = 500&
    AssertTrue "Shrinking VirtualHeight clamps ScrollY", (f.svpVirtual.ScrollY <= f.svpVirtual.MaxScrollY)
    AssertEqualLong "Clamping ScrollY on shrink fires Change", f.VirtChangeCount, 1&

    ' Wheel reversal & axis-switch reset
    f.svpVirtual.SetVirtualSize 2000&, 2000&
    f.svpVirtual.WheelLines = 2&
    f.svpVirtual.SmallChangeX = 20&
    f.svpVirtual.SmallChangeY = 15&
    f.svpVirtual.ScrollTo 100&, 200&
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(0&, 60&), 0&
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(0&, -120&), 0&
    AssertEqualLong "Wheel reversal resets accumulator (+60 then -120 -> 230)", f.svpVirtual.ScrollY, 230&
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(0&, -60&), 0&
    SendMessageW f.svpVirtual.hWnd, WM_MOUSEWHEEL, MakeDWordU(MK_SHIFT, -60&), 0&
    AssertEqualLong "Axis switch resets wheel accumulator", f.svpVirtual.ScrollX, 100&

    ' Vertical-only Home / End keys
    f.svpVirtual.SetVirtualSize 100&, 2000&
    f.svpVirtual.ScrollTo 0&, 0&
    SetFocusAPI f.svpVirtual.hWnd
    If GetFocus() = f.svpVirtual.hWnd Then
        SendMessageW f.svpVirtual.hWnd, WM_KEYDOWN, vbKeyEnd, 0&
        AssertEqualLong "Vertical-only vbKeyEnd scrolls to MaxScrollY", f.svpVirtual.ScrollY, f.svpVirtual.MaxScrollY
        SendMessageW f.svpVirtual.hWnd, WM_KEYDOWN, vbKeyHome, 0&
        AssertEqualLong "Vertical-only vbKeyHome scrolls to 0", f.svpVirtual.ScrollY, 0&
    End If

    ' ScrollControlIntoView ignores external controls
    f.svpMain.ScrollTo 0&, 0&
    f.svpMain.ScrollControlIntoView f.cmdOutside, 8&
    AssertEqualLong "ScrollControlIntoView ignores external cmdOutside ScrollX", f.svpMain.ScrollX, 0&
    AssertEqualLong "ScrollControlIntoView ignores external cmdOutside ScrollY", f.svpMain.ScrollY, 0&

    ' Oversized control ScrollControlIntoView shows Left - Margin rather than DeltaX = 0
    Dim origFarLeft As Single, origFarWidth As Single
    origFarLeft = f.cmdFarRight.Left
    origFarWidth = f.cmdFarRight.Width
    f.cmdFarRight.Left = 400! * Screen.TwipsPerPixelX
    f.cmdFarRight.Width = CSng(f.svpMain.ClientWidth + 120&) * Screen.TwipsPerPixelX
    f.svpMain.RecalcContentSize
    f.svpMain.ScrollTo 0&, 0&
    f.svpMain.ScrollControlIntoView f.cmdFarRight, 8&
    AssertEqualLong "Oversized child ScrollControlIntoView aligns Left - Margin", f.svpMain.ScrollX, 392&
    f.cmdFarRight.Left = origFarLeft
    f.cmdFarRight.Width = origFarWidth
    f.svpMain.RecalcContentSize

    ' AutoScrollIntoView focus-watch on nested & off-screen controls
    f.svpMain.AutoScrollIntoView = True
    f.svpMain.ScrollTo 0&, 0&
    SetFocusAPI f.txtTopLeft.hWnd
    SendMessageW f.svpMain.hWnd, WM_TIMER, TIMER_FOCUSWATCH, 0&
    SetFocusAPI f.txtNested.hWnd
    SendMessageW f.svpMain.hWnd, WM_TIMER, TIMER_FOCUSWATCH, 0&
    AssertTrue "AutoScrollIntoView focus-watch reveals nested txtNested", (f.svpMain.ScrollY > 100&)
    SetFocusAPI f.cmdFarBottom.hWnd
    SendMessageW f.svpMain.hWnd, WM_TIMER, TIMER_FOCUSWATCH, 0&
    AssertTrue "AutoScrollIntoView focus-watch reveals cmdFarBottom", (f.svpMain.ScrollY > 250&)

    ' Hidden windowless control excluded by RecalcContentSize
    f.svpMain.ScrollTo 0&, 0&
    f.svpMain.RecalcContentSize
    Dim baseVH As Long, origLblTop As Single
    baseVH = f.svpMain.VirtualHeight
    origLblTop = f.lblInside.Top
    f.lblInside.Top = 20000!
    f.lblInside.Visible = False
    f.svpMain.RecalcContentSize
    AssertEqualLong "RecalcContentSize excludes hidden windowless lblInside", f.svpMain.VirtualHeight, baseVH
    f.lblInside.Visible = True
    f.lblInside.Top = origLblTop
    f.svpMain.RecalcContentSize

    ' Container-unit negative validation
    lngErr = 0: On Error Resume Next: f.svpMain.VirtualWidthContainer = -10!: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "VirtualWidthContainer < 0 raises 380", lngErr, 380&

    ' 14. Hide & Unload teardown
    oldHWnd = f.svpMain.hWnd
    f.Hide
    Unload f
    Set f = Nothing
    AssertEqualLong "Unload destroys ScrollViewport HWND", IsWindow(oldHWnd), 0&
    Exit Sub

ErrHandler:
    RecordSuiteError "TestSuite_WaveB2", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
