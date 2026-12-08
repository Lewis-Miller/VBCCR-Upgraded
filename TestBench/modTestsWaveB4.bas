Attribute VB_Name = "modTestsWaveB4"
Option Explicit

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Type BITMAPINFO
    bmiHeader As BITMAPINFOHEADER
    bmiColors(0 To 3) As Byte
End Type

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateDIBSection Lib "gdi32" (ByVal hDC As Long, ByRef pbmi As BITMAPINFO, ByVal iUsage As Long, ByRef ppvBits As Long, ByVal hSection As Long, ByVal dwOffset As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function GetPixel Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long

Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101
Private Const WM_CHAR As Long = &H102
Private Const WM_SETCURSOR As Long = &H20
Private Const WM_PRINTCLIENT As Long = &H318
Private Const HTCLIENT As Long = 1
Private Const IDC_ARROW As Long = 32512&

Private Function RenderControlToDIB(ByVal CtrlHWnd As Long, ByVal OutW As Long, ByVal OutH As Long, ByRef hMemDCOut As Long, ByRef hDibOut As Long, ByRef hOldBmpOut As Long) As Boolean
    Dim tBMI As BITMAPINFO, pBits As Long
    hMemDCOut = CreateCompatibleDC(0&)
    If hMemDCOut = 0 Then Exit Function
    With tBMI.bmiHeader
        .biSize = 40
        .biWidth = OutW
        .biHeight = -OutH
        .biPlanes = 1
        .biBitCount = 32
        .biCompression = 0
    End With
    hDibOut = CreateDIBSection(hMemDCOut, tBMI, 0&, pBits, 0&, 0&)
    If hDibOut = 0 Then
        DeleteDC hMemDCOut
        hMemDCOut = 0
        Exit Function
    End If
    hOldBmpOut = SelectObject(hMemDCOut, hDibOut)
    Dim RC As RECT, hBr As Long
    RC.Left = 0: RC.Top = 0: RC.Right = OutW: RC.Bottom = OutH
    hBr = CreateSolidBrush(RGB(255, 255, 255))
    FillRect hMemDCOut, RC, hBr
    DeleteObject hBr
    SendMessageW CtrlHWnd, WM_PRINTCLIENT, hMemDCOut, 0&
    RenderControlToDIB = True
End Function

Private Sub FreeDIB(ByRef hMemDC As Long, ByRef hDib As Long, ByRef hOldBmp As Long)
    If hMemDC <> 0 Then
        If hOldBmp <> 0 Then SelectObject hMemDC, hOldBmp
        If hDib <> 0 Then DeleteObject hDib
        DeleteDC hMemDC
    End If
    hMemDC = 0
    hDib = 0
    hOldBmp = 0
End Sub

Private Function HasGreenDominantPixel(ByVal hDC As Long, ByVal X0 As Long, ByVal X1 As Long, ByVal Y0 As Long, ByVal Y1 As Long) As Boolean
    Dim X As Long, Y As Long, px As Long, R As Long, G As Long, B As Long
    For Y = Y0 To Y1
        For X = X0 To X1
            px = GetPixel(hDC, X, Y)
            R = px And &HFF&
            G = (px And &HFF00&) \ &H100&
            B = (px And &HFF0000) \ &H10000
            If G > 180 And R < 60 And B < 60 Then
                HasGreenDominantPixel = True
                Exit Function
            End If
        Next X
    Next Y
End Function

Private Function HasRedDominantPixel(ByVal hDC As Long, ByVal X0 As Long, ByVal X1 As Long, ByVal Y0 As Long, ByVal Y1 As Long) As Boolean
    Dim X As Long, Y As Long, px As Long, R As Long, G As Long, B As Long
    For Y = Y0 To Y1
        For X = X0 To X1
            px = GetPixel(hDC, X, Y)
            R = px And &HFF&
            G = (px And &HFF00&) \ &H100&
            B = (px And &HFF0000) \ &H10000
            If R > 180 And G < 60 And B < 60 Then
                HasRedDominantPixel = True
                Exit Function
            End If
        Next X
    Next Y
End Function

Private Function HasBlueDominantPixel(ByVal hDC As Long, ByVal X0 As Long, ByVal X1 As Long, ByVal Y0 As Long, ByVal Y1 As Long) As Boolean
    Dim X As Long, Y As Long, px As Long, R As Long, G As Long, B As Long
    For Y = Y0 To Y1
        For X = X0 To X1
            px = GetPixel(hDC, X, Y)
            R = px And &HFF&
            G = (px And &HFF00&) \ &H100&
            B = (px And &HFF0000) \ &H10000
            If B > 180 And R < 60 And G < 60 Then
                HasBlueDominantPixel = True
                Exit Function
            End If
        Next X
    Next Y
End Function

Private Function HasMagentaDominantPixel(ByVal hDC As Long, ByVal X0 As Long, ByVal X1 As Long, ByVal Y0 As Long, ByVal Y1 As Long) As Boolean
    Dim X As Long, Y As Long, px As Long, R As Long, G As Long, B As Long
    For Y = Y0 To Y1
        For X = X0 To X1
            px = GetPixel(hDC, X, Y)
            R = px And &HFF&
            G = (px And &HFF00&) \ &H100&
            B = (px And &HFF0000) \ &H10000
            If R > 180 And B > 180 And G < 60 Then
                HasMagentaDominantPixel = True
                Exit Function
            End If
        Next X
    Next Y
End Function

Private Function HasDarkTextPixel(ByVal hDC As Long, ByVal X0 As Long, ByVal X1 As Long, ByVal Y0 As Long, ByVal Y1 As Long) As Boolean
    Dim X As Long, Y As Long, px As Long, R As Long, G As Long, B As Long
    For Y = Y0 To Y1
        For X = X0 To X1
            px = GetPixel(hDC, X, Y)
            R = px And &HFF&
            G = (px And &HFF00&) \ &H100&
            B = (px And &HFF0000) \ &H10000
            If G > 90 And R < 40 And B < 40 Then
                HasDarkTextPixel = True
                Exit Function
            End If
        Next X
    Next Y
End Function

Public Sub TestSuite_WaveB4()
    On Error GoTo ErrHandler
    Dim f As frmWaveB4
    Dim lngErr As Long
    Dim oldHWnds(0 To 4) As Long
    Dim hMemDC As Long, hDib As Long, hOldBmp As Long
    Dim RC As RECT, CW As Long, CH As Long
    Dim hArrow As Long
    Dim StartTick As Long
    Dim px As Long, R As Long, G As Long, B As Long

    LogLine vbNullString
    LogLine "--- Suite 19: Wave B4 Control (ToggleSwitch) ---"

    Set f = New frmWaveB4
    Load f
    f.Show

    ' 1. Handles, Subclassing, Defaults
    AssertTrue "tglMain.hWnd <> 0", (f.tglMain.hWnd <> 0)
    AssertEqualLong "tglMain.hWnd = hWndUserControl", f.tglMain.hWnd, f.tglMain.hWndUserControl
    AssertTrue "tglMain SubclassIsAttached", SubclassIsAttached(f.tglMain.hWnd, f.tglMain.object)
    AssertTrue "tglBefore SubclassIsAttached", SubclassIsAttached(f.tglBefore.hWnd, f.tglBefore.object)
    AssertTrue "tglBeforeSplit SubclassIsAttached", SubclassIsAttached(f.tglBeforeSplit.hWnd, f.tglBeforeSplit.object)
    AssertTrue "tglAfterSplit SubclassIsAttached", SubclassIsAttached(f.tglAfterSplit.hWnd, f.tglAfterSplit.object)
    AssertTrue "tglTransparent SubclassIsAttached", SubclassIsAttached(f.tglTransparent.hWnd, f.tglTransparent.object)

    AssertTrue "Default Value = False", (f.tglMain.Value = False)
    AssertEqualLong "Default TextPlacement = TglTextAfter", f.tglMain.TextPlacement, TglTextAfter
    AssertEqualLong "Default Style = TglStyleModern", f.tglMain.Style, TglStyleModern
    AssertTrue "Default Animated = True", f.tglMain.Animated
    AssertTrue "Default DPIScale = True", f.tglMain.DPIScale
    AssertTrue "Default UseMnemonic = True", f.tglMain.UseMnemonic
    AssertEqualLong "Default SwitchWidth = 40", f.tglMain.SwitchWidth, 40&
    AssertEqualLong "Default SwitchHeight = 20", f.tglMain.SwitchHeight, 20&
    AssertEqualLong "Default TextGap = 8", f.tglMain.TextGap, 8&
    AssertTrue "Default Enabled = True", f.tglMain.Enabled
    AssertTrue "Default Locked = False", (f.tglMain.Locked = False)
    AssertEqualLong "tglBefore placement = TglTextBefore", f.tglBefore.TextPlacement, TglTextBefore
    AssertEqualLong "tglBeforeSplit placement = TglTextBeforeSplit", f.tglBeforeSplit.TextPlacement, TglTextBeforeSplit
    AssertEqualLong "tglAfterSplit placement = TglTextAfterSplit", f.tglAfterSplit.TextPlacement, TglTextAfterSplit

    ' 2. Programmatic Value vs Toggle() Event Ordering & BeforeToggle Cancel
    f.BeforeToggleCount = 0: f.ChangeCount = 0: f.ClickCount = 0: f.EventLog = vbNullString
    f.tglMain.Value = True
    AssertTrue "Programmatic Value = True applied", f.tglMain.Value
    AssertEqualLong "Programmatic Value raises Change once", f.ChangeCount, 1&
    AssertEqualLong "Programmatic Value skips BeforeToggle", f.BeforeToggleCount, 0&
    AssertEqualLong "Programmatic Value skips Click", f.ClickCount, 0&

    f.tglMain.Value = True
    AssertEqualLong "Setting same Value is no-op", f.ChangeCount, 1&

    f.BeforeToggleCount = 0: f.ChangeCount = 0: f.ClickCount = 0: f.EventLog = vbNullString
    f.tglMain.Toggle
    AssertTrue "Toggle() flips Value to False", (f.tglMain.Value = False)
    AssertEqualLong "Toggle() BeforeToggleCount = 1", f.BeforeToggleCount, 1&
    AssertEqualLong "Toggle() ChangeCount = 1", f.ChangeCount, 1&
    AssertEqualLong "Toggle() ClickCount = 1", f.ClickCount, 1&
    AssertEqualStr "Toggle() exact event sequence", f.EventLog, "BeforeToggle|Change|Click|"

    f.CancelNextToggle = True
    f.BeforeToggleCount = 0: f.ChangeCount = 0: f.ClickCount = 0: f.EventLog = vbNullString
    f.tglMain.Toggle
    AssertTrue "Canceled BeforeToggle preserves Value = False", (f.tglMain.Value = False)
    AssertEqualLong "Canceled Toggle fired BeforeToggle", f.BeforeToggleCount, 1&
    AssertEqualLong "Canceled Toggle skips Change", f.ChangeCount, 0&
    AssertEqualLong "Canceled Toggle skips Click", f.ClickCount, 0&

    ' 3. Locked & Enabled Semantics
    f.tglMain.Locked = True
    f.tglMain.Toggle
    AssertTrue "Locked blocks Toggle()", (f.tglMain.Value = False)
    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeySpace, 0&
    SendMessageW f.tglMain.hWnd, WM_KEYUP, vbKeySpace, 0&
    AssertTrue "Locked blocks Space key", (f.tglMain.Value = False)
    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeyRight, 0&
    AssertTrue "Locked blocks Right arrow", (f.tglMain.Value = False)
    f.tglMain.Value = True
    AssertTrue "Locked still permits programmatic Value = True", f.tglMain.Value
    f.tglMain.Locked = False

    f.tglMain.Enabled = False
    f.tglMain.Toggle
    AssertTrue "Disabled blocks Toggle()", f.tglMain.Value
    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeyLeft, 0&
    AssertTrue "Disabled blocks Left arrow", f.tglMain.Value
    f.tglMain.Enabled = True

    ' 4. Unicode Captions & Validation Guards
    Dim uniCap As String
    uniCap = "Uni-" & ChrW$(&H2713) & "-" & ChrW$(&HC9)
    f.tglMain.Caption = uniCap
    f.tglMain.OnCaption = "On-" & ChrW$(&H2714)
    f.tglMain.OffCaption = "Off-" & ChrW$(&H2717)
    AssertEqualStr "Unicode Caption round-trip", f.tglMain.Caption, uniCap
    AssertEqualStr "Unicode OnCaption round-trip", f.tglMain.OnCaption, "On-" & ChrW$(&H2714)
    AssertEqualStr "Unicode OffCaption round-trip", f.tglMain.OffCaption, "Off-" & ChrW$(&H2717)
    f.tglMain.OnCaption = vbNullString
    f.tglMain.OffCaption = vbNullString

    On Error Resume Next
    Err.Clear: f.tglMain.TextPlacement = 99: lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Invalid TextPlacement raises Err 380", lngErr, 380&

    On Error Resume Next
    Err.Clear: f.tglMain.Style = 99: lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Invalid Style raises Err 380", lngErr, 380&

    On Error Resume Next
    Err.Clear: f.tglMain.SwitchWidth = 5: lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "SwitchWidth < 20 raises Err 380", lngErr, 380&

    On Error Resume Next
    Err.Clear: f.tglMain.SwitchHeight = 200: lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "SwitchHeight > 100 raises Err 380", lngErr, 380&

    On Error Resume Next
    Err.Clear: f.tglMain.TextGap = -1: lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "TextGap < 0 raises Err 380", lngErr, 380&

    ' 5. AutoSize Check
    Dim wEmpty As Single, wLong As Single
    f.tglMain.DPIScale = False
    f.tglMain.AutoSize = True
    f.tglMain.Caption = vbNullString
    wEmpty = f.tglMain.Width
    f.tglMain.Caption = "A Much Longer Toggle Switch Caption"
    wLong = f.tglMain.Width
    AssertTrue "AutoSize widens control for caption vs empty", (wLong > wEmpty)
    f.tglMain.AutoSize = False

    ' 6. Keyboard Space / Left / Right, KeyDown/KeyUp/KeyPress events, KeyCode=0 suppress & RTL
    f.tglMain.Animated = False
    f.tglMain.Value = False
    f.KeyDownCount = 0: f.KeyUpCount = 0: f.KeyPressCount = 0: f.LastKeyChar = 0
    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeySpace, 0&
    SendMessageW f.tglMain.hWnd, WM_KEYUP, vbKeySpace, 0&
    AssertTrue "Space key toggles False -> True", f.tglMain.Value
    AssertEqualLong "Space key fires KeyDown", f.KeyDownCount, 1&
    AssertEqualLong "Space key fires KeyUp", f.KeyUpCount, 1&

    f.SuppressNextKeyDown = True
    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeySpace, 0&
    SendMessageW f.tglMain.hWnd, WM_KEYUP, vbKeySpace, 0&
    AssertTrue "KeyDown KeyCode=0 suppresses Space toggle", f.tglMain.Value

    SendMessageW f.tglMain.hWnd, WM_CHAR, Asc("a"), 0&
    AssertEqualLong "WM_CHAR fires KeyPress", f.KeyPressCount, 1&
    AssertEqualLong "WM_CHAR passes KeyChar 'a'", CLng(f.LastKeyChar), CLng(Asc("a"))

    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeyLeft, 0&
    AssertTrue "Left arrow sets Value = False", (f.tglMain.Value = False)

    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeyRight, 0&
    AssertTrue "Right arrow sets Value = True", f.tglMain.Value

    ' RightToLeft arrow mirroring (requires LTR/RTL safe handling)
    f.tglMain.RightToLeftMode = CCRightToLeftModeNoControl
    f.tglMain.RightToLeft = True
    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeyLeft, 0&
    AssertTrue "RTL Left arrow sets Value = True", f.tglMain.Value
    SendMessageW f.tglMain.hWnd, WM_KEYDOWN, vbKeyRight, 0&
    AssertTrue "RTL Right arrow sets Value = False", (f.tglMain.Value = False)
    f.tglMain.RightToLeft = False

    ' 7. Offscreen 32-bit DIB Pixel Geometry Checks for All 4 TextPlacement Modes + Styles + Transparency
    ' Case A: tglMain = TglTextAfter -> Green switch on LEFT, absent on FAR RIGHT
    f.tglMain.TextPlacement = TglTextAfter
    f.tglMain.Animated = False
    f.tglMain.DPIScale = False
    f.tglMain.SwitchWidth = 40
    f.tglMain.SwitchHeight = 20
    f.tglMain.TextGap = 8
    f.tglMain.BackColor = vbWhite
    f.tglMain.ForeColor = vbBlack
    f.tglMain.OnColor = &HFF00&     ' RGB(0, 255, 0)
    f.tglMain.Caption = "Cap"
    f.tglMain.Value = True
    GetClientRect f.tglMain.hWnd, RC
    CW = RC.Right - RC.Left: CH = RC.Bottom - RC.Top
    AssertTrue "DIB alloc for tglMain (TextAfter)", RenderControlToDIB(f.tglMain.hWnd, CW, CH, hMemDC, hDib, hOldBmp)
    If hMemDC <> 0 Then
        AssertTrue "TextAfter green switch present on left", HasGreenDominantPixel(hMemDC, 2, 46, 0, CH - 1)
        AssertTrue "TextAfter no green switch on far right", (HasGreenDominantPixel(hMemDC, CW - 46, CW - 2, 0, CH - 1) = False)
        Call FreeDIB(hMemDC, hDib, hOldBmp)
    End If

    ' Case B: tglBeforeSplit -> Red switch pinned to RIGHT edge, absent on LEFT
    f.tglBeforeSplit.Animated = False
    f.tglBeforeSplit.DPIScale = False
    f.tglBeforeSplit.SwitchWidth = 40
    f.tglBeforeSplit.SwitchHeight = 20
    f.tglBeforeSplit.BackColor = vbWhite
    f.tglBeforeSplit.OnColor = &HFF& ' RGB(255, 0, 0)
    f.tglBeforeSplit.Caption = "Row"
    f.tglBeforeSplit.Value = True
    GetClientRect f.tglBeforeSplit.hWnd, RC
    CW = RC.Right - RC.Left: CH = RC.Bottom - RC.Top
    AssertTrue "DIB alloc for tglBeforeSplit", RenderControlToDIB(f.tglBeforeSplit.hWnd, CW, CH, hMemDC, hDib, hOldBmp)
    If hMemDC <> 0 Then
        AssertTrue "TextBeforeSplit red switch pinned at right", HasRedDominantPixel(hMemDC, CW - 48, CW - 2, 0, CH - 1)
        AssertTrue "TextBeforeSplit no red switch on left", (HasRedDominantPixel(hMemDC, 2, 46, 0, CH - 1) = False)
        Call FreeDIB(hMemDC, hDib, hOldBmp)
    End If

    ' Case C: tglAfterSplit -> Blue switch pinned to LEFT edge, Dark-Green caption pinned at RIGHT edge!
    f.tglAfterSplit.Animated = False
    f.tglAfterSplit.DPIScale = False
    f.tglAfterSplit.SwitchWidth = 40
    f.tglAfterSplit.SwitchHeight = 20
    f.tglAfterSplit.TextGap = 8
    f.tglAfterSplit.BackColor = vbWhite
    f.tglAfterSplit.OnColor = &HFF0000 ' RGB(0, 0, 255)
    f.tglAfterSplit.ForeColor = &H8000& ' RGB(0, 128, 0) dark green text
    f.tglAfterSplit.Caption = "MMMM"
    f.tglAfterSplit.Value = True
    GetClientRect f.tglAfterSplit.hWnd, RC
    CW = RC.Right - RC.Left: CH = RC.Bottom - RC.Top
    AssertTrue "DIB alloc for tglAfterSplit", RenderControlToDIB(f.tglAfterSplit.hWnd, CW, CH, hMemDC, hDib, hOldBmp)
    If hMemDC <> 0 Then
        AssertTrue "TextAfterSplit blue switch pinned on left", HasBlueDominantPixel(hMemDC, 2, 48, 0, CH - 1)
        AssertTrue "TextAfterSplit dark-green text absent immediately after switch", (HasDarkTextPixel(hMemDC, 50, CW \ 2, 0, CH - 1) = False)
        AssertTrue "TextAfterSplit dark-green text right-aligned at far right", HasDarkTextPixel(hMemDC, CW - 70, CW - 2, 0, CH - 1)
        Call FreeDIB(hMemDC, hDib, hOldBmp)
    End If

    ' Case D: tglBefore -> Text first, Magenta switch immediately after text (not at x=4, not at far right edge)
    f.tglBefore.Animated = False
    f.tglBefore.DPIScale = False
    f.tglBefore.SwitchWidth = 40
    f.tglBefore.SwitchHeight = 20
    f.tglBefore.TextGap = 8
    f.tglBefore.BackColor = vbWhite
    f.tglBefore.OnColor = &HFF00FF ' RGB(255, 0, 255)
    f.tglBefore.Caption = "Hi"
    f.tglBefore.Value = True
    GetClientRect f.tglBefore.hWnd, RC
    CW = RC.Right - RC.Left: CH = RC.Bottom - RC.Top
    AssertTrue "DIB alloc for tglBefore", RenderControlToDIB(f.tglBefore.hWnd, CW, CH, hMemDC, hDib, hOldBmp)
    If hMemDC <> 0 Then
        AssertTrue "TextBefore no magenta switch at left origin", (HasMagentaDominantPixel(hMemDC, 0, 10, 0, CH - 1) = False)
        AssertTrue "TextBefore magenta switch follows short text", HasMagentaDominantPixel(hMemDC, 12, 90, 0, CH - 1)
        AssertTrue "TextBefore magenta switch not pinned to far right", (HasMagentaDominantPixel(hMemDC, CW - 30, CW - 1, 0, CH - 1) = False)
        Call FreeDIB(hMemDC, hDib, hOldBmp)
    End If

    ' Case E: TglStyleFilled Off renders OffColor pixels inside pill
    f.tglMain.Style = TglStyleFilled
    f.tglMain.OffColor = &HFF& ' Red off track
    f.tglMain.Value = False
    GetClientRect f.tglMain.hWnd, RC
    CW = RC.Right - RC.Left: CH = RC.Bottom - RC.Top
    AssertTrue "DIB alloc for Filled Off", RenderControlToDIB(f.tglMain.hWnd, CW, CH, hMemDC, hDib, hOldBmp)
    If hMemDC <> 0 Then
        AssertTrue "Filled Off draws OffColor pill", HasRedDominantPixel(hMemDC, 2, 48, 0, CH - 1)
        Call FreeDIB(hMemDC, hDib, hOldBmp)
    End If
    f.tglMain.Style = TglStyleModern

    ' Case F: Transparent background matches parent fraHost tint (&HE0D0C0) with VisualStyles True AND False
    GetClientRect f.tglTransparent.hWnd, RC
    CW = RC.Right - RC.Left: CH = RC.Bottom - RC.Top
    AssertTrue "DIB alloc for tglTransparent", RenderControlToDIB(f.tglTransparent.hWnd, CW, CH, hMemDC, hDib, hOldBmp)
    If hMemDC <> 0 Then
        px = GetPixel(hMemDC, 1, 1)
        R = px And &HFF&
        G = (px And &HFF00&) \ &H100&
        B = (px And &HFF0000) \ &H10000
        AssertTrue "Transparent VisualStyles=True R~192 (" & CStr(R) & "," & CStr(G) & "," & CStr(B) & ")", (R >= 180 And R <= 210 And G >= 195 And G <= 225 And B >= 210 And B <= 240)

        f.tglTransparent.VisualStyles = False
        SendMessageW f.tglTransparent.hWnd, WM_PRINTCLIENT, hMemDC, 0&
        px = GetPixel(hMemDC, 1, 1)
        R = px And &HFF&
        G = (px And &HFF00&) \ &H100&
        B = (px And &HFF0000) \ &H10000
        AssertTrue "Transparent VisualStyles=False R~192 (" & CStr(R) & "," & CStr(G) & "," & CStr(B) & ")", (R >= 180 And R <= 210 And G >= 195 And G <= 225 And B >= 210 And B <= 240)
        f.tglTransparent.VisualStyles = True
        Call FreeDIB(hMemDC, hDib, hOldBmp)
    End If

    ' Case G: SwH > SwW pill geometry clamp renders cleanly without GDI+ error
    f.tglMain.SwitchWidth = 20
    f.tglMain.SwitchHeight = 60
    GetClientRect f.tglMain.hWnd, RC
    CW = RC.Right - RC.Left: CH = RC.Bottom - RC.Top
    AssertTrue "DIB alloc for SwH > SwW clamp", RenderControlToDIB(f.tglMain.hWnd, CW, CH, hMemDC, hDib, hOldBmp)
    If hMemDC <> 0 Then Call FreeDIB(hMemDC, hDib, hOldBmp)
    f.tglMain.SwitchWidth = 40
    f.tglMain.SwitchHeight = 20

    ' 8. Empty & Invalid MouseIcon Guards
    Dim picBadSrc As GDIPicture, picBadBmp As IPictureDisp
    Set picBadSrc = New GDIPicture
    picBadSrc.CreateBlank 8, 8, &HFFFFFFFF
    Set picBadBmp = picBadSrc.ToIPictureDisp(vbWhite)
    On Error Resume Next
    Err.Clear
    Set f.tglMain.MouseIcon = picBadBmp
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Non-icon MouseIcon raises Err 380", lngErr, 380&
    Set picBadBmp = Nothing
    Set picBadSrc = Nothing
    f.tglMain.MousePointer = 99
    Set f.tglMain.MouseIcon = Nothing
    hArrow = LoadCursorW(0&, IDC_ARROW)
    If hArrow <> 0 Then SetCursor hArrow
    SendMessageW f.tglMain.hWnd, WM_SETCURSOR, f.tglMain.hWnd, HTCLIENT
    AssertTrue "Empty MouseIcon WM_SETCURSOR preserves cursor", (GetCursor() <> 0)
    f.tglMain.MousePointer = 0

    ' 9. Animated toggle completion check
    f.tglMain.Animated = True
    f.tglMain.Value = False
    f.tglMain.Toggle
    AssertTrue "Animated Toggle() sets Value = True immediately", f.tglMain.Value
    StartTick = GetTickCount()
    Do While (GetTickCount() - StartTick) < 160&
        DoEvents
    Loop
    AssertTrue "Control healthy after animation", (IsWindow(f.tglMain.hWnd) <> 0)

    ' 10. Clean Unload & HWND Destruction Verification
    oldHWnds(0) = f.tglMain.hWnd
    oldHWnds(1) = f.tglBefore.hWnd
    oldHWnds(2) = f.tglBeforeSplit.hWnd
    oldHWnds(3) = f.tglAfterSplit.hWnd
    oldHWnds(4) = f.tglTransparent.hWnd

    f.Hide
    Unload f
    Set f = Nothing

    AssertEqualLong "tglMain HWND destroyed", IsWindow(oldHWnds(0)), 0&
    AssertEqualLong "tglBefore HWND destroyed", IsWindow(oldHWnds(1)), 0&
    AssertEqualLong "tglBeforeSplit HWND destroyed", IsWindow(oldHWnds(2)), 0&
    AssertEqualLong "tglAfterSplit HWND destroyed", IsWindow(oldHWnds(3)), 0&
    AssertEqualLong "tglTransparent HWND destroyed", IsWindow(oldHWnds(4)), 0&
    Exit Sub
ErrHandler:
    RecordSuiteError "TestSuite_WaveB4", Err.Number, Err.Description
    On Error Resume Next
    Call FreeDIB(hMemDC, hDib, hOldBmp)
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
