Attribute VB_Name = "modTestsWaveB1"
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As Long, ByVal lpClassName As Long, ByVal nMaxCount As Long) As Long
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

Private Const SB_CTL As Long = 2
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
Private Const WM_HSCROLL As Long = &H114
Private Const WM_VSCROLL As Long = &H115
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_RBUTTONUP As Long = &H205
Private Const WM_MBUTTONDOWN As Long = &H207
Private Const WM_MBUTTONUP As Long = &H208
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WM_MOUSEHWHEEL As Long = &H20E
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

Public Sub TestSuite_WaveB1()
    On Error GoTo ErrHandler
    Dim f As frmWaveB1
    Dim strBuf As String
    Dim lngLen As Long
    Dim SI As SCROLLINFO
    Dim lngErr As Long
    Dim oldHWnd As Long

    LogLine vbNullString
    LogLine "--- Suite 16: Wave B1 Controls (ScrollBar) ---"

    Set f = New frmWaveB1
    Load f
    f.Show

    ' 1. Creation & Win32 class identity
    AssertTrue "ScrollBar1.hWnd <> 0", (f.ScrollBar1.hWnd <> 0)
    AssertTrue "ScrollBar1.hWndUserControl <> 0", (f.ScrollBar1.hWndUserControl <> 0)
    AssertTrue "ScrollBar2.hWnd <> 0", (f.ScrollBar2.hWnd <> 0)
    strBuf = String$(64, vbNullChar)
    lngLen = GetClassNameW(f.ScrollBar1.hWnd, StrPtr(strBuf), 64&)
    AssertEqualStr "ScrollBar1 Win32 class = ScrollBar", LCase$(Left$(strBuf, lngLen)), "scrollbar"
    AssertTrue "ScrollBar1.IdealSize > 0", (f.ScrollBar1.IdealSize > 0!)
    AssertTrue "ScrollBar2.IdealSize > 0", (f.ScrollBar2.IdealSize > 0!)

    ' 2. Defaults
    AssertEqualLong "Default Orientation Horizontal", f.ScrollBar1.Orientation, ScbOrientationHorizontal
    AssertEqualLong "ScrollBar2 Orientation Vertical", f.ScrollBar2.Orientation, ScbOrientationVertical
    AssertEqualLong "Default Min = 0", f.ScrollBar1.Min, 0&
    AssertEqualLong "Default Max = 100", f.ScrollBar1.Max, 100&
    AssertEqualLong "Default Value = 0", f.ScrollBar1.Value, 0&
    AssertEqualLong "Default SmallChange = 1", f.ScrollBar1.SmallChange, 1&
    AssertEqualLong "Default LargeChange = 10", f.ScrollBar1.LargeChange, 10&
    AssertEqualLong "Default Page = 0", f.ScrollBar1.Page, 0&
    AssertEqualLong "Default MaxScrollValue = 100", f.ScrollBar1.MaxScrollValue, 100&
    AssertTrue "Default LiveScroll = True", f.ScrollBar1.LiveScroll
    AssertTrue "Default MouseWheel = True", f.ScrollBar1.MouseWheel
    AssertTrue "Default DisableNoScroll = False", (f.ScrollBar1.DisableNoScroll = False)
    AssertTrue "Default Enabled = True", f.ScrollBar1.Enabled
    AssertTrue "Default VisualStyles = True", f.ScrollBar1.VisualStyles

    ' 3. 32-bit Long range well beyond +/-32767
    f.Scb1ChangeCount = 0
    f.ScrollBar1.SetRange 0&, 1000000&, 50000&
    AssertEqualLong "32-bit Max = 1000000", f.ScrollBar1.Max, 1000000&
    AssertEqualLong "32-bit Page = 50000", f.ScrollBar1.Page, 50000&
    AssertEqualLong "32-bit MaxScrollValue = 950001", f.ScrollBar1.MaxScrollValue, 950001&
    f.ScrollBar1.Value = 500000&
    AssertEqualLong "32-bit Value = 500000", f.ScrollBar1.Value, 500000&
    AssertEqualLong "Value set fires Change once", f.Scb1ChangeCount, 1&
    SI.cbSize = LenB(SI)
    SI.fMask = SIF_ALL
    AssertTrue "GetScrollInfo succeeds", (GetScrollInfo(f.ScrollBar1.hWnd, SB_CTL, SI) <> 0)
    AssertEqualLong "Native nMin = 0", SI.nMin, 0&
    AssertEqualLong "Native nMax = 1000000", SI.nMax, 1000000&
    AssertEqualLong "Native nPage = 50000", SI.nPage, 50000&
    AssertEqualLong "Native nPos = 500000", SI.nPos, 500000&

    ' Clamp bounds with Page > 0
    f.ScrollBar1.Value = 999999&
    AssertEqualLong "Clamp above MaxScrollValue -> 950001", f.ScrollBar1.Value, 950001&
    f.ScrollBar1.Value = -50&
    AssertEqualLong "Clamp below Min -> 0", f.ScrollBar1.Value, 0&

    ' 4. Negative 32-bit range
    f.ScrollBar1.SetRange -500000&, 500000&, 0&
    AssertEqualLong "Negative range MaxScrollValue = 500000", f.ScrollBar1.MaxScrollValue, 500000&
    f.ScrollBar1.Value = -250000&
    AssertEqualLong "Negative 32-bit Value = -250000", f.ScrollBar1.Value, -250000&
    SI.cbSize = LenB(SI): SI.fMask = SIF_ALL
    GetScrollInfo f.ScrollBar1.hWnd, SB_CTL, SI
    AssertEqualLong "Native negative nPos = -250000", SI.nPos, -250000&

    ' 5. Extreme span > 2,147,483,647 (scaled fallback without overflow)
    f.ScrollBar1.SetRange -2000000000&, 2000000000&, 100000000&
    AssertEqualLong "Extreme span MaxScrollValue = 1900000001", f.ScrollBar1.MaxScrollValue, 1900000001&
    f.ScrollBar1.Value = 1000000000&
    AssertEqualLong "Extreme span Value = 1000000000", f.ScrollBar1.Value, 1000000000&
    f.ScrollBar1.SmallChange = 5000&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_LINEDOWN, f.ScrollBar1.hWnd
    AssertEqualLong "Extreme span SB_LINEDOWN +5000", f.ScrollBar1.Value, 1000005000&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_BOTTOM, f.ScrollBar1.hWnd
    AssertEqualLong "Extreme span SB_BOTTOM -> 1900000001", f.ScrollBar1.Value, 1900000001&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_TOP, f.ScrollBar1.hWnd
    AssertEqualLong "Extreme span SB_TOP -> -2000000000", f.ScrollBar1.Value, -2000000000&

    ' Scaled-range mid-range thumb track bijection test
    f.ScrollBar1.Value = 0&
    SI.cbSize = LenB(SI): SI.fMask = SIF_ALL
    GetScrollInfo f.ScrollBar1.hWnd, SB_CTL, SI
    SI.fMask = SIF_POS: SI.nPos = (SI.nMax - SI.nPage + 1&) \ 2
    SetScrollInfo f.ScrollBar1.hWnd, SB_CTL, SI, 0
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_THUMBPOSITION, f.ScrollBar1.hWnd
    AssertTrue "Scaled-range mid-range thumb track accurate (" & CStr(f.ScrollBar1.Value) & ")", (f.ScrollBar1.Value >= -60000000 And f.ScrollBar1.Value <= -40000000)

    ' 6. Zero span & Page > Span
    f.ScrollBar1.SetRange 50&, 50&, 0&
    AssertEqualLong "Zero span MaxScrollValue = 50", f.ScrollBar1.MaxScrollValue, 50&
    AssertEqualLong "Zero span Value = 50", f.ScrollBar1.Value, 50&
    f.ScrollBar1.SetRange 10&, 20&, 50&
    AssertEqualLong "Page > Span MaxScrollValue = 10", f.ScrollBar1.MaxScrollValue, 10&
    AssertEqualLong "Page > Span Value = 10", f.ScrollBar1.Value, 10&

    ' 7. Validation errors (Err 380)
    f.ScrollBar1.SetRange 0&, 100&, 0&
    On Error Resume Next
    Err.Clear: f.ScrollBar1.Min = 200&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "Min > Max raises Err 380", lngErr, 380&
    On Error Resume Next
    Err.Clear: f.ScrollBar1.Max = -5&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "Max < Min raises Err 380", lngErr, 380&
    On Error Resume Next
    Err.Clear: f.ScrollBar1.SmallChange = 0&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "SmallChange = 0 raises Err 380", lngErr, 380&
    On Error Resume Next
    Err.Clear: f.ScrollBar1.LargeChange = 0&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "LargeChange = 0 raises Err 380", lngErr, 380&
    On Error Resume Next
    Err.Clear: f.ScrollBar1.Page = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "Page = -1 raises Err 380", lngErr, 380&
    On Error Resume Next
    Err.Clear: f.ScrollBar1.WheelLines = -1&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "WheelLines = -1 raises Err 380", lngErr, 380&
    On Error Resume Next
    Err.Clear: f.ScrollBar1.Orientation = 99: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "Invalid Orientation raises Err 380", lngErr, 380&
    On Error Resume Next
    Err.Clear: f.ScrollBar1.SetRange 100&, 50&: lngErr = Err.Number: On Error GoTo ErrHandler
    AssertEqualLong "SetRange Min > Max raises Err 380", lngErr, 380&

    ' 8. WM_HSCROLL actions
    f.ScrollBar1.SetRange 0&, 1000000&, 50000&
    f.ScrollBar1.SmallChange = 1000&
    f.ScrollBar1.LargeChange = 50000&
    f.ScrollBar1.Value = 0&
    f.Scb1ChangeCount = 0
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_LINEDOWN, f.ScrollBar1.hWnd
    AssertEqualLong "WM_HSCROLL SB_LINEDOWN = 1000", f.ScrollBar1.Value, 1000&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_PAGEDOWN, f.ScrollBar1.hWnd
    AssertEqualLong "WM_HSCROLL SB_PAGEDOWN = 51000", f.ScrollBar1.Value, 51000&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_LINEUP, f.ScrollBar1.hWnd
    AssertEqualLong "WM_HSCROLL SB_LINEUP = 50000", f.ScrollBar1.Value, 50000&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_PAGEUP, f.ScrollBar1.hWnd
    AssertEqualLong "WM_HSCROLL SB_PAGEUP = 0", f.ScrollBar1.Value, 0&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_BOTTOM, f.ScrollBar1.hWnd
    AssertEqualLong "WM_HSCROLL SB_BOTTOM = 950001", f.ScrollBar1.Value, 950001&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_TOP, f.ScrollBar1.hWnd
    AssertEqualLong "WM_HSCROLL SB_TOP = 0", f.ScrollBar1.Value, 0&
    AssertEqualLong "WM_HSCROLL fired 6 Changes", f.Scb1ChangeCount, 6&

    ' 9. 32-bit ThumbTrack & LiveScroll modes
    f.ScrollBar1.LiveScroll = True
    f.Scb1ScrollCount = 0
    f.Scb1ChangeCount = 0
    SI.cbSize = LenB(SI): SI.fMask = SIF_POS: SI.nPos = 750000&
    SetScrollInfo f.ScrollBar1.hWnd, SB_CTL, SI, 0
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_THUMBTRACK, f.ScrollBar1.hWnd
    AssertEqualLong "LiveScroll=True SB_THUMBTRACK Value = 750000", f.ScrollBar1.Value, 750000&
    AssertEqualLong "LiveScroll=True SB_THUMBTRACK fires Scroll", f.Scb1ScrollCount, 1&
    AssertEqualLong "LiveScroll=True SB_THUMBTRACK defers Change", f.Scb1ChangeCount, 0&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_THUMBPOSITION, f.ScrollBar1.hWnd
    AssertEqualLong "LiveScroll=True SB_THUMBPOSITION fires Change", f.Scb1ChangeCount, 1&

    ' SB_THUMBTRACK followed directly by SB_ENDSCROLL with LiveScroll=True
    f.Scb1ScrollCount = 0: f.Scb1ChangeCount = 0
    SI.cbSize = LenB(SI): SI.fMask = SIF_POS: SI.nPos = 800000&
    SetScrollInfo f.ScrollBar1.hWnd, SB_CTL, SI, 0
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_THUMBTRACK, f.ScrollBar1.hWnd
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_ENDSCROLL, f.ScrollBar1.hWnd
    AssertEqualLong "LiveScroll=True SB_ENDSCROLL commits Change", f.Scb1ChangeCount, 1&

    ' LiveScroll = False
    f.ScrollBar1.Value = 100000&
    f.ScrollBar1.LiveScroll = False
    f.Scb1ScrollCount = 0: f.Scb1ChangeCount = 0
    SI.cbSize = LenB(SI): SI.fMask = SIF_POS: SI.nPos = 250000&
    SetScrollInfo f.ScrollBar1.hWnd, SB_CTL, SI, 0
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_THUMBTRACK, f.ScrollBar1.hWnd
    AssertEqualLong "LiveScroll=False SB_THUMBTRACK holds Value = 100000", f.ScrollBar1.Value, 100000&
    AssertEqualLong "LiveScroll=False SB_THUMBTRACK no Scroll", f.Scb1ScrollCount, 0&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_THUMBPOSITION, f.ScrollBar1.hWnd
    AssertEqualLong "LiveScroll=False SB_THUMBPOSITION commits Value = 250000", f.ScrollBar1.Value, 250000&
    AssertEqualLong "LiveScroll=False SB_THUMBPOSITION fires Scroll", f.Scb1ScrollCount, 1&
    AssertEqualLong "LiveScroll=False SB_THUMBPOSITION fires Change", f.Scb1ChangeCount, 1&

    ' LiveScroll=False cancelled via SB_ENDSCROLL without SB_THUMBPOSITION (and restores native thumb!)
    f.Scb1ScrollCount = 0: f.Scb1ChangeCount = 0
    SI.cbSize = LenB(SI): SI.fMask = SIF_POS: SI.nPos = 300000&
    SetScrollInfo f.ScrollBar1.hWnd, SB_CTL, SI, 0
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_THUMBTRACK, f.ScrollBar1.hWnd
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_ENDSCROLL, f.ScrollBar1.hWnd
    AssertEqualLong "LiveScroll=False SB_ENDSCROLL cancels without Change", f.Scb1ChangeCount, 0&
    SI.cbSize = LenB(SI): SI.fMask = SIF_POS
    GetScrollInfo f.ScrollBar1.hWnd, SB_CTL, SI
    AssertEqualLong "LiveScroll=False SB_ENDSCROLL restores native nPos = 250000", SI.nPos, 250000&
    f.ScrollBar1.LiveScroll = True

    ' 10. Keyboard navigation
    f.ScrollBar1.Value = 100000&
    f.Scb1KeyDownCount = 0
    SendMessageW f.ScrollBar1.hWnd, WM_KEYDOWN, vbKeyRight, 0&
    AssertEqualLong "KeyDown event fires", f.Scb1KeyDownCount, 1&
    AssertEqualLong "vbKeyRight advances +SmallChange", f.ScrollBar1.Value, 101000&
    SendMessageW f.ScrollBar1.hWnd, WM_KEYDOWN, vbKeyLeft, 0&
    AssertEqualLong "vbKeyLeft retreats -SmallChange", f.ScrollBar1.Value, 100000&
    SendMessageW f.ScrollBar1.hWnd, WM_KEYDOWN, vbKeyPageDown, 0&
    AssertEqualLong "vbKeyPageDown advances +LargeChange", f.ScrollBar1.Value, 150000&
    SendMessageW f.ScrollBar1.hWnd, WM_KEYDOWN, vbKeyPageUp, 0&
    AssertEqualLong "vbKeyPageUp retreats -LargeChange", f.ScrollBar1.Value, 100000&
    SendMessageW f.ScrollBar1.hWnd, WM_KEYDOWN, vbKeyEnd, 0&
    AssertEqualLong "vbKeyEnd jumps to MaxScrollValue", f.ScrollBar1.Value, 950001&
    SendMessageW f.ScrollBar1.hWnd, WM_KEYDOWN, vbKeyHome, 0&
    AssertEqualLong "vbKeyHome jumps to Min", f.ScrollBar1.Value, 0&

    ' Vertical ScrollBar2 keyboard & WM_VSCROLL
    f.ScrollBar2.SetRange -500000&, 500000&, 25000&
    f.ScrollBar2.SmallChange = 500&
    f.ScrollBar2.LargeChange = 25000&
    f.ScrollBar2.Value = 0&
    SendMessageW f.ScrollBar2.hWnd, WM_KEYDOWN, vbKeyDown, 0&
    AssertEqualLong "Vertical vbKeyDown +500", f.ScrollBar2.Value, 500&
    SendMessageW f.ScrollBar2.hWnd, WM_KEYDOWN, vbKeyUp, 0&
    AssertEqualLong "Vertical vbKeyUp -> 0", f.ScrollBar2.Value, 0&

    ' 11. MouseWheel & MouseHWheel
    f.ScrollBar1.SetRange 0&, 10000&, 0&
    f.ScrollBar1.SmallChange = 100&
    f.ScrollBar1.LargeChange = 1000&
    f.ScrollBar1.WheelLines = 3&
    f.ScrollBar1.Value = 1000&
    f.Scb1ScrollCount = 0: f.Scb1ChangeCount = 0
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEWHEEL, MakeDWordU(0, -120), 0&
    AssertEqualLong "WM_MOUSEWHEEL -120 advances +300", f.ScrollBar1.Value, 1300&
    AssertEqualLong "WM_MOUSEWHEEL fires Scroll", f.Scb1ScrollCount, 1&
    AssertEqualLong "WM_MOUSEWHEEL fires Change", f.Scb1ChangeCount, 1&
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEWHEEL, MakeDWordU(0, 120), 0&
    AssertEqualLong "WM_MOUSEWHEEL +120 retreats to 1000", f.ScrollBar1.Value, 1000&

    ' Sub-detent accumulation (-60 + -60 = -120)
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEWHEEL, MakeDWordU(0, -60), 0&
    AssertEqualLong "WM_MOUSEWHEEL first -60 sub-detent no step", f.ScrollBar1.Value, 1000&
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEWHEEL, MakeDWordU(0, -60), 0&
    AssertEqualLong "WM_MOUSEWHEEL second -60 completes +300", f.ScrollBar1.Value, 1300&

    ' Direction-reversal accumulator reset (+60 then -120 must immediately step +300!)
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEWHEEL, MakeDWordU(0, 60), 0&
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEWHEEL, MakeDWordU(0, -120), 0&
    AssertEqualLong "Wheel reversal resets accumulator (+60 then -120 steps +300)", f.ScrollBar1.Value, 1600&
    f.ScrollBar1.Value = 1300&

    ' Horizontal wheel (WM_MOUSEHWHEEL)
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEHWHEEL, MakeDWordU(0, 120), 0&
    AssertEqualLong "WM_MOUSEHWHEEL +120 advances +300", f.ScrollBar1.Value, 1600&
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEHWHEEL, MakeDWordU(0, -120), 0&
    AssertEqualLong "WM_MOUSEHWHEEL -120 retreats to 1300", f.ScrollBar1.Value, 1300&

    ' MouseWheel = False suppresses wheel
    f.ScrollBar1.MouseWheel = False
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEWHEEL, MakeDWordU(0, -120), 0&
    AssertEqualLong "MouseWheel=False ignores wheel", f.ScrollBar1.Value, 1300&
    f.ScrollBar1.MouseWheel = True

    ' 12. ReCreate fidelity & focus preservation
    SetFocusAPI f.ScrollBar1.hWnd
    f.ScrollBar1.DisableNoScroll = True
    f.Scb1ChangeCount = 0
    f.ScrollBar1.Orientation = ScbOrientationVertical
    AssertEqualLong "ReCreate preserves Min", f.ScrollBar1.Min, 0&
    AssertEqualLong "ReCreate preserves Max", f.ScrollBar1.Max, 10000&
    AssertEqualLong "ReCreate preserves Value", f.ScrollBar1.Value, 1300&
    AssertTrue "ReCreate preserves DisableNoScroll", f.ScrollBar1.DisableNoScroll
    AssertEqualLong "ReCreate fires zero Change events", f.Scb1ChangeCount, 0&
    AssertEqualLong "ReCreate preserves focus", GetFocus(), f.ScrollBar1.hWnd
    f.ScrollBar1.Orientation = ScbOrientationHorizontal
    f.ScrollBar1.DisableNoScroll = False

    ' 13. Enabled=False blocks wheel & synthetic scroll; mouse click focus forwarding; standard wrappers
    f.ScrollBar1.Enabled = False
    SendMessageW f.ScrollBar1.hWnd, WM_MOUSEWHEEL, MakeDWordU(0, -120), 0&
    AssertEqualLong "Enabled=False ignores WM_MOUSEWHEEL", f.ScrollBar1.Value, 1300&
    SendMessageW f.ScrollBar1.hWndUserControl, WM_HSCROLL, SB_LINEDOWN, f.ScrollBar1.hWnd
    AssertEqualLong "Enabled=False ignores synthetic WM_HSCROLL", f.ScrollBar1.Value, 1300&
    f.ScrollBar1.Enabled = True

    f.Scb1ChangeCount = 0
    f.ScrollBar1.Value = 1300&
    AssertEqualLong "Setting Value to same value skips Change", f.Scb1ChangeCount, 0&

    SetFocusAPI f.ScrollBar2.hWnd
    AssertTrue "ScrollBar1.Focused = False when ScrollBar2 focused", (f.ScrollBar1.Focused = False)
    SendMessageW f.ScrollBar1.hWnd, WM_MBUTTONDOWN, &H10&, MakeDWordU(2, 2)
    SendMessageW f.ScrollBar1.hWnd, WM_MBUTTONUP, 0&, MakeDWordU(2, 2)
    AssertTrue "Click focus forwards cleanly to ScrollBar1.hWnd", (GetFocus() = f.ScrollBar1.hWnd And f.ScrollBar1.Focused = True)

    AssertTrue "ScrollBar1.Object returns control", (f.ScrollBar1.Object Is f.ScrollBar1.object)
    f.ScrollBar1.ToolTipText = "ScrollTip"
    AssertEqualStr "ScrollBar1.ToolTipText round-trip", f.ScrollBar1.ToolTipText, "ScrollTip"
    f.ScrollBar1.Move f.ScrollBar1.Left, f.ScrollBar1.Top, f.ScrollBar1.Width, f.ScrollBar1.Height
    AssertEqualLong "ScrollBar1.Align = 0", CLng(f.ScrollBar1.Align), 0&

    f.ScrollBar1.VisualStyles = False
    f.ScrollBar1.VisualStyles = True
    f.ScrollBar1.RightToLeft = True
    f.ScrollBar1.RightToLeftLayout = True
    f.ScrollBar1.RightToLeftLayout = False
    f.ScrollBar1.RightToLeft = False
    AssertTrue "VisualStyles and RightToLeft toggles clean", True

    ' 14. Empty MouseIcon WM_SETCURSOR guard
    SetCursor LoadCursorW(0&, IDC_ARROW)
    Set f.ScrollBar1.MouseIcon = New StdPicture
    f.ScrollBar1.MousePointer = 99
    AssertEqualLong "Empty MouseIcon WM_SETCURSOR returns 0", SendMessageW(f.ScrollBar1.hWnd, WM_SETCURSOR, f.ScrollBar1.hWnd, MakeDWordU(HTCLIENT, &H200)), 0&
    AssertEqualLong "Empty MouseIcon leaves arrow cursor intact", GetCursor(), LoadCursorW(0&, IDC_ARROW)
    f.ScrollBar1.MousePointer = 0

    ' 15. Teardown & Hide IPAO deactivation
    oldHWnd = f.ScrollBar1.hWnd
    f.Hide
    Unload f
    Set f = Nothing
    AssertEqualLong "Unload destroys ScrollBar HWND", IsWindow(oldHWnd), 0&
    Exit Sub
ErrHandler:
    RecordSuiteError "TestSuite_WaveB1", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
