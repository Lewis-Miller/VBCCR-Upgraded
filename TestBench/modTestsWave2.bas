Attribute VB_Name = "modTestsWave2"
Option Explicit

Private Type TB_RECT2
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type TB_NMHDR2
    hWndFrom As Long
    IDFrom As Long
    Code As Long
End Type
Private Type TB_NMCUSTOMDRAW
    hdr As TB_NMHDR2
    dwDrawStage As Long
    hDC As Long
    RC As TB_RECT2
    dwItemSpec As Long
    uItemState As Long
    lItemlParam As Long
End Type

Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function LoadIconW Lib "user32" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Private Declare Function CopyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

Public Sub TestSuite_Wave2()
    On Error GoTo Wave2Err
    Dim f As frmWave2
    Dim hDCScreen As Long
    Dim hBmp As Long
    Dim hIcon As Long
    Dim oBmp As IPictureDisp
    Dim oIcon As IPictureDisp
    Dim sUni As String
    Dim lngBefore As Long
    Dim sngW As Single
    Dim sngH As Single
    Dim sngOrigLeft As Single
    Dim blnPrev As Boolean
    Const IDI_APPLICATION As Long = 32512
    Const IDC_ARROW As Long = 32512
    Const WM_SETCURSOR As Long = &H20

    LogLine vbNullString
    LogLine "--- Suite 6: Wave 2 Controls (Buttons & ProgressBar) ---"

    AssertTrue "ComCtl v6 active (GetComCtlVersion >= 6)", (GetComCtlVersion() >= 6)
    AssertTrue "ComCtlsSupportLevel >= 2", (ComCtlsSupportLevel() >= 2)

    sUni = "Test " & ChrW$(&H2603)

    hDCScreen = GetDC(0&)
    If hDCScreen <> 0 Then
        hBmp = CreateCompatibleBitmap(hDCScreen, 16&, 16&)
        If hBmp <> 0 Then
            Set oBmp = PictureFromHandle(hBmp, vbPicTypeBitmap)
            If oBmp Is Nothing Then DeleteObject hBmp
        End If
        ReleaseDC 0&, hDCScreen
    End If
    hIcon = CopyIcon(LoadIconW(0&, IDI_APPLICATION))
    If hIcon <> 0 Then
        Set oIcon = PictureFromHandle(hIcon, vbPicTypeIcon)
        If oIcon Is Nothing Then DestroyIcon hIcon
    End If
    AssertTrue "Wave 2 GDI fixtures created", (Not oBmp Is Nothing And Not oIcon Is Nothing)

    Set f = New frmWave2
    Load f
    f.Show
    DoEvents

    If Not oBmp Is Nothing Then
        f.ImageList1.ImageWidth = 16
        f.ImageList1.ImageHeight = 16
        f.ImageList1.ListImages.Add , "img1", oBmp
    End If

    ' 1. CommandLink
    AssertTrue "CommandLink hWnd <> 0", (f.CommandLink1.hWnd <> 0)
    f.CommandLink1.Caption = sUni
    AssertEqualStr "CommandLink Unicode Caption round-trip", f.CommandLink1.Caption, sUni
    f.CommandLink1.Caption = vbNullString
    AssertEqualStr "CommandLink empty Caption round-trip", f.CommandLink1.Caption, vbNullString
    f.CommandLink1.Caption = "Continue &Next"
    f.CommandLink1.Hint = sUni
    AssertEqualStr "CommandLink Unicode Hint round-trip", f.CommandLink1.Hint, sUni
    f.CommandLink1.Hint = vbNullString
    AssertEqualStr "CommandLink empty Hint round-trip", f.CommandLink1.Hint, vbNullString
    f.CommandLink1.Hint = "Proceed to step 2"
    lngBefore = f.CmdLinkClicks
    f.CommandLink1.Value = True
    AssertEqualLong "CommandLink.Value = True fires Click", f.CmdLinkClicks, lngBefore + 1
    f.CommandLink1.Pushed = True
    AssertTrue "CommandLink.Pushed round-trip True", f.CommandLink1.Pushed
    f.CommandLink1.Pushed = False
    f.CommandLink1.SetShield True
    f.CommandLink1.SetShield False
    AssertTrue "CommandLink.GetIdealHeight > 0", (f.CommandLink1.GetIdealHeight() > 0)
    sngOrigLeft = f.CommandLink1.Left
    f.CommandLink1.Transparent = True
    f.CommandLink1.Refresh
    DoEvents
    f.CommandLink1.Left = sngOrigLeft + 120
    f.CommandLink1.Refresh
    DoEvents
    AssertTrue "CommandLink Transparent move clean", (f.CommandLink1.hWnd <> 0)
    f.CommandLink1.Left = sngOrigLeft
    f.CommandLink1.Transparent = False
    If Not oIcon Is Nothing Then Set f.CommandLink1.Picture = oIcon
    Set f.CommandLink1.Picture = Nothing
    AssertTrue "CommandLink Picture assign/clear clean", (f.CommandLink1.Picture Is Nothing)

    ' 2. ProgressBar
    AssertTrue "ProgressBar hWnd <> 0", (f.ProgressBar1.hWnd <> 0)
    f.ProgressBar1.Min = 10
    f.ProgressBar1.Max = 210
    AssertEqualLong "ProgressBar.Min = 10", f.ProgressBar1.Min, 10&
    AssertEqualLong "ProgressBar.Max = 210", f.ProgressBar1.Max, 210&
    lngBefore = f.PrbChanges
    f.ProgressBar1 = 42
    AssertEqualLong "ProgressBar default Value property", f.ProgressBar1.Value, 42&
    AssertEqualLong "ProgressBar.Change fired", f.PrbChanges, lngBefore + 1
    f.ProgressBar1.Step = 50000
    AssertEqualLong "ProgressBar.Step Long = 50000", f.ProgressBar1.Step, 50000&
    f.ProgressBar1.Step = 10
    f.ProgressBar1.StepIt
    AssertEqualLong "ProgressBar.StepIt -> 52", f.ProgressBar1.Value, 52&
    f.ProgressBar1.Increment 5
    AssertEqualLong "ProgressBar.Increment(5) -> 57", f.ProgressBar1.Value, 57&
    f.ProgressBar1.Value = -99
    AssertEqualLong "ProgressBar clamp to Min (10)", f.ProgressBar1.Value, 10&
    f.ProgressBar1.Value = 999
    AssertEqualLong "ProgressBar clamp to Max (210)", f.ProgressBar1.Value, 210&
    f.ProgressBar1.Value = 110
    f.ProgressBar1.State = PrbStatePaused
    AssertEqualLong "ProgressBar.State = Paused", CLng(f.ProgressBar1.State), CLng(PrbStatePaused)
    f.ProgressBar1.State = PrbStateError
    AssertEqualLong "ProgressBar.State = Error", CLng(f.ProgressBar1.State), CLng(PrbStateError)
    f.ProgressBar1.State = PrbStateNormal
    f.ProgressBar1.Scrolling = PrbScrollingMarquee
    f.ProgressBar1.MarqueeAnimation = True
    f.ProgressBar1.MarqueeAnimation = False
    f.ProgressBar1.Scrolling = PrbScrollingStandard
    f.ProgressBar1.Orientation = PrbOrientationVertical
    f.ProgressBar1.Orientation = PrbOrientationHorizontal
    f.ProgressBar1.Text = "{0}/{2} ({3}%)"
    f.ProgressBar1.Refresh
    DoEvents
    f.ProgressBar1.ShowInTaskBar = True
    AssertTrue "ProgressBar.ShowInTaskBar = True", f.ProgressBar1.ShowInTaskBar
    f.ProgressBar1.ShowInTaskBar = False
    AssertTrue "ProgressBar.ShowInTaskBar = False", (f.ProgressBar1.ShowInTaskBar = False)

    ' Wave A3 ProgressBar regressions
    f.ProgressBar1.Value = 110
    lngBefore = f.PrbChanges
    f.ProgressBar1.Orientation = PrbOrientationVertical
    f.ProgressBar1.Orientation = PrbOrientationHorizontal
    f.ProgressBar1.SmoothReverse = True
    f.ProgressBar1.SmoothReverse = False
    AssertEqualLong "ProgressBar ReCreate no spurious Change", f.PrbChanges, lngBefore
    AssertEqualLong "ProgressBar ReCreate preserves Value", f.ProgressBar1.Value, 110&

    blnPrev = f.ProgressBar1.StepAutoReset
    f.ProgressBar1.StepAutoReset = False
    f.ProgressBar1.Step = -500
    f.ProgressBar1.StepIt
    AssertEqualLong "ProgressBar StepIt negative step clamps to Min", f.ProgressBar1.Value, 10&
    f.ProgressBar1.Step = 500
    f.ProgressBar1.StepIt
    AssertEqualLong "ProgressBar StepIt positive step clamps to Max", f.ProgressBar1.Value, 210&
    f.ProgressBar1.Step = 10
    f.ProgressBar1.StepAutoReset = blnPrev
    f.ProgressBar1.Value = 110

    f.ProgressBar1.ShowInTaskBar = True
    f.ProgressBar1.Min = -1500000000
    f.ProgressBar1.Max = 1500000000
    f.ProgressBar1.Value = 0
    AssertEqualLong "ProgressBar large signed range Value = 0", f.ProgressBar1.Value, 0&
    f.ProgressBar1.Max = 210
    f.ProgressBar1.Min = 10
    f.ProgressBar1.ShowInTaskBar = False

    SetCursor LoadCursorW(0&, IDC_ARROW)
    f.ProgressBar1.MousePointer = vbCustom
    Set f.ProgressBar1.MouseIcon = New StdPicture
    SendMessageW f.ProgressBar1.hWnd, WM_SETCURSOR, f.ProgressBar1.hWnd, 1&
    AssertTrue "ProgressBar empty MouseIcon keeps non-zero cursor", (GetCursor() <> 0)
    f.ProgressBar1.MousePointer = vbDefault
    Set f.ProgressBar1.MouseIcon = Nothing

    ' 3. CommandButtonW
    AssertTrue "CommandButtonW hWnd <> 0", (f.CommandButtonW1.hWnd <> 0)
    f.CommandButtonW1.Caption = sUni
    AssertEqualStr "CommandButtonW Unicode Caption", f.CommandButtonW1.Caption, sUni
    f.CommandButtonW1.Caption = vbNullString
    AssertEqualStr "CommandButtonW empty Caption", f.CommandButtonW1.Caption, vbNullString
    f.CommandButtonW1.Caption = "Action &Button"
    lngBefore = f.CmdBtnClicks
    f.CommandButtonW1 = True
    AssertEqualLong "CommandButtonW default Value = True fires Click", f.CmdBtnClicks, lngBefore + 1
    f.CommandButtonW1.Alignment = vbLeftJustify
    f.CommandButtonW1.VerticalAlignment = CCVerticalAlignmentTop
    f.CommandButtonW1.WordWrap = False
    f.CommandButtonW1.Appearance = CCAppearanceFlat
    f.CommandButtonW1.Appearance = CCAppearance3D
    f.CommandButtonW1.SplitButton = True
    f.CommandButtonW1.SplitButtonAlignment = CCLeftRightAlignmentLeft
    f.CommandButtonW1.SplitButtonNoSplit = True
    f.CommandButtonW1.SplitButtonNoSplit = False
    If Not oIcon Is Nothing Then Set f.CommandButtonW1.SplitButtonGlyph = oIcon
    If Not oBmp Is Nothing Then Set f.CommandButtonW1.SplitButtonGlyph = oBmp
    Set f.CommandButtonW1.SplitButtonGlyph = Nothing
    AssertTrue "CommandButtonW SplitButtonGlyph icon/bitmap/clear ok", (f.CommandButtonW1.SplitButtonGlyph Is Nothing)
    f.CommandButtonW1.GetIdealSize sngW, sngH
    AssertTrue "CommandButtonW.GetIdealSize > 0", (sngW > 0 And sngH > 0)
    If f.ImageList1.ListImages.Count > 0 Then
        Set f.CommandButtonW1.ImageList = f.ImageList1
        f.CommandButtonW1.ImageList = "(None)"
    End If
    AssertTrue "CommandButtonW ImageList attach/detach ok", (f.CommandButtonW1.ImageList Is Nothing)
    f.CommandButtonW1.Style = vbButtonGraphical
    If Not oBmp Is Nothing Then Set f.CommandButtonW1.Picture = oBmp
    f.CommandButtonW1.UseMaskColor = True
    f.CommandButtonW1.Refresh
    DoEvents
    Set f.CommandButtonW1.Picture = Nothing
    f.CommandButtonW1.UseMaskColor = False
    f.CommandButtonW1.Style = vbButtonStandard
    AssertEqualLong "CommandButtonW Style back to Standard", CLng(f.CommandButtonW1.Style), CLng(vbButtonStandard)
    ' Wave A2 regressions: PerformClick disabled guard, themed graphical 64-byte DTTOPTS + text/disabled paint, transparent move/theme invalidation, MousePointer=99 empty MouseIcon
    lngBefore = f.CmdBtnClicks
    f.CommandButtonW1.Enabled = False
    f.CommandButtonW1.PerformClick
    DoEvents
    AssertEqualLong "CommandButtonW disabled PerformClick does not fire Click", f.CmdBtnClicks, lngBefore
    f.CommandButtonW1.Enabled = True
    f.CommandButtonW1.Style = vbButtonGraphical
    f.CommandButtonW1.VisualStyles = True
    f.CommandButtonW1.Caption = "Themed &Graphical"
    If Not oBmp Is Nothing Then Set f.CommandButtonW1.Picture = oBmp
    If Not oBmp Is Nothing Then Set f.CommandButtonW1.DownPicture = oBmp
    If Not oIcon Is Nothing Then Set f.CommandButtonW1.DisabledPicture = oIcon
    f.CommandButtonW1.Enabled = False
    f.CommandButtonW1.Refresh
    DoEvents
    f.CommandButtonW1.Enabled = True
    f.CommandButtonW1.Refresh
    DoEvents
    Set f.CommandButtonW1.Picture = Nothing
    Set f.CommandButtonW1.DownPicture = Nothing
    Set f.CommandButtonW1.DisabledPicture = Nothing
    f.CommandButtonW1.Style = vbButtonStandard
    f.CommandButtonW1.Transparent = True
    f.CommandButtonW1.Left = f.CommandButtonW1.Left + 120
    DoEvents
    SendMessageW f.CommandButtonW1.hWnd, &H31A, 0, 0
    DoEvents
    f.CommandButtonW1.Left = f.CommandButtonW1.Left - 120
    f.CommandButtonW1.Transparent = False
    f.CommandButtonW1.MousePointer = 99
    Set f.CommandButtonW1.MouseIcon = Nothing
    AssertEqualLong "CommandButtonW Wave A2 pointer=99 cleanup", CLng(f.CommandButtonW1.MousePointer), 99&
    f.CommandButtonW1.MousePointer = 0

    ' 4. CheckBoxW
    AssertTrue "CheckBoxW hWnd <> 0", (f.CheckBoxW1.hWnd <> 0)
    f.CheckBoxW1.Caption = sUni
    AssertEqualStr "CheckBoxW Unicode Caption", f.CheckBoxW1.Caption, sUni
    f.CheckBoxW1.Caption = vbNullString
    AssertEqualStr "CheckBoxW empty Caption", f.CheckBoxW1.Caption, vbNullString
    f.CheckBoxW1.Caption = "Check &Me"
    lngBefore = f.ChkClicks
    f.CheckBoxW1 = vbChecked
    AssertEqualLong "CheckBoxW default Value = vbChecked", CLng(f.CheckBoxW1.Value), CLng(vbChecked)
    AssertEqualLong "CheckBoxW Click fired on change", f.ChkClicks, lngBefore + 1
    f.CheckBoxW1 = vbGrayed
    AssertEqualLong "CheckBoxW = vbGrayed", CLng(f.CheckBoxW1.Value), CLng(vbGrayed)
    f.CheckBoxW1 = vbUnchecked
    AssertEqualLong "CheckBoxW = vbUnchecked", CLng(f.CheckBoxW1.Value), CLng(vbUnchecked)
    f.CheckBoxW1.Alignment = CCLeftRightAlignmentRight
    f.CheckBoxW1.TextAlignment = vbCenter
    f.CheckBoxW1.PushLike = True
    f.CheckBoxW1.Appearance = CCAppearanceFlat
    f.CheckBoxW1.Style = vbButtonGraphical
    f.CheckBoxW1.Value = vbChecked
    f.CheckBoxW1.Refresh
    DoEvents
    f.CheckBoxW1.Style = vbButtonStandard
    f.CheckBoxW1.PushLike = False
    AssertEqualLong "CheckBoxW Style back to Standard", CLng(f.CheckBoxW1.Style), CLng(vbButtonStandard)
    ' Wave A2 regressions: ForeColor preservation across Appearance, themed graphical 64-byte DTTOPTS + disabled/grayed paint, transparent move/theme invalidation
    f.CheckBoxW1.ForeColor = vbBlue
    f.CheckBoxW1.Appearance = CCAppearanceFlat
    AssertEqualLong "CheckBoxW ForeColor preserved on Flat", CLng(f.CheckBoxW1.ForeColor), CLng(vbBlue)
    f.CheckBoxW1.Appearance = CCAppearance3D
    AssertEqualLong "CheckBoxW ForeColor preserved on 3D", CLng(f.CheckBoxW1.ForeColor), CLng(vbBlue)
    f.CheckBoxW1.ForeColor = vbButtonText
    f.CheckBoxW1.Style = vbButtonGraphical
    f.CheckBoxW1.VisualStyles = True
    If Not oBmp Is Nothing Then Set f.CheckBoxW1.Picture = oBmp
    f.CheckBoxW1.Value = vbChecked
    f.CheckBoxW1.Enabled = False
    f.CheckBoxW1.Refresh
    DoEvents
    f.CheckBoxW1.Enabled = True
    f.CheckBoxW1.Value = vbGrayed
    f.CheckBoxW1.Refresh
    DoEvents
    f.CheckBoxW1.Value = vbUnchecked
    Set f.CheckBoxW1.Picture = Nothing
    f.CheckBoxW1.Style = vbButtonStandard
    f.CheckBoxW1.Transparent = True
    f.CheckBoxW1.Left = f.CheckBoxW1.Left + 120
    DoEvents
    SendMessageW f.CheckBoxW1.hWnd, &H31A, 0, 0
    DoEvents
    f.CheckBoxW1.Left = f.CheckBoxW1.Left - 120
    f.CheckBoxW1.Transparent = False
    AssertTrue "CheckBoxW Wave A2 transparent/theme cycle clean", (f.CheckBoxW1.hWnd <> 0)

    ' 5. OptionButtonW
    AssertTrue "OptionButtonW1 hWnd <> 0", (f.OptionButtonW1.hWnd <> 0)
    AssertTrue "OptionButtonW2 hWnd <> 0", (f.OptionButtonW2.hWnd <> 0)
    f.OptionButtonW1.Caption = sUni
    AssertEqualStr "OptionButtonW Unicode Caption (no &)", f.OptionButtonW1.Caption, sUni
    f.OptionButtonW1.Caption = "Choice &1 " & ChrW$(&H2603)
    f.OptionButtonW2.Caption = "Choice &2"
    lngBefore = f.Opt1Clicks
    f.OptionButtonW1.Value = True
    DoEvents
    AssertTrue "OptionButtonW1.Value = True", (f.OptionButtonW1.Value = True)
    AssertEqualLong "OptionButtonW1 Click fired", f.Opt1Clicks, lngBefore + 1
    lngBefore = f.Opt2Clicks
    f.OptionButtonW2.Value = True
    DoEvents
    blnPrev = f.OptionButtonW1.Value
    AssertTrue "OptionButtonW2.Value = True", (f.OptionButtonW2.Value = True)
    AssertTrue "OptionButtonW mutual exclusivity cleared OptionButtonW1", (blnPrev = False)
    AssertEqualLong "OptionButtonW2 Click fired", f.Opt2Clicks, lngBefore + 1
    f.OptionButtonW1.Style = vbButtonGraphical
    f.OptionButtonW1.Refresh
    DoEvents
    f.OptionButtonW1.Style = vbButtonStandard
    AssertEqualLong "OptionButtonW1 Style back to Standard", CLng(f.OptionButtonW1.Style), CLng(vbButtonStandard)
    ' Wave A2 regressions: ForeColor preservation across Appearance, themed graphical 64-byte DTTOPTS + radio sync, transparent move/theme invalidation
    f.OptionButtonW1.ForeColor = vbBlue
    f.OptionButtonW1.Appearance = CCAppearanceFlat
    AssertEqualLong "OptionButtonW ForeColor preserved on Flat", CLng(f.OptionButtonW1.ForeColor), CLng(vbBlue)
    f.OptionButtonW1.Appearance = CCAppearance3D
    AssertEqualLong "OptionButtonW ForeColor preserved on 3D", CLng(f.OptionButtonW1.ForeColor), CLng(vbBlue)
    f.OptionButtonW1.ForeColor = vbButtonText
    f.OptionButtonW1.Style = vbButtonGraphical
    f.OptionButtonW1.VisualStyles = True
    If Not oBmp Is Nothing Then Set f.OptionButtonW1.Picture = oBmp
    f.OptionButtonW1.Value = True
    DoEvents
    AssertTrue "OptionButtonW2 cleared when OptionButtonW1 Graphical = True", (f.OptionButtonW2.Value = False)
    f.OptionButtonW1.Enabled = False
    f.OptionButtonW1.Refresh
    DoEvents
    f.OptionButtonW1.Enabled = True
    f.OptionButtonW2.Value = True
    DoEvents
    AssertTrue "OptionButtonW1 cleared when OptionButtonW2 = True", (f.OptionButtonW1.Value = False)
    Set f.OptionButtonW1.Picture = Nothing
    f.OptionButtonW1.Style = vbButtonStandard
    f.OptionButtonW1.Transparent = True
    f.OptionButtonW1.Left = f.OptionButtonW1.Left + 120
    DoEvents
    SendMessageW f.OptionButtonW1.hWnd, &H31A, 0, 0
    DoEvents
    f.OptionButtonW1.Left = f.OptionButtonW1.Left - 120
    f.OptionButtonW1.Transparent = False
    AssertTrue "OptionButtonW Wave A2 transparent/theme cycle clean", (f.OptionButtonW1.hWnd <> 0)

    Set oBmp = Nothing
    Set oIcon = Nothing

    ' UseThemeForeColor + NM_CUSTOMDRAW themed ForeColor checks
    f.CommandButtonW1.SplitButton = False
    Call VerifyButtonCustomDraw(f.CommandButtonW1, "CommandButtonW")
    Call VerifyButtonCustomDraw(f.CheckBoxW1, "CheckBoxW")
    Call VerifyButtonCustomDraw(f.OptionButtonW1, "OptionButtonW")

    Unload f
    Set f = Nothing
    AssertTrue "Wave 2 form Unload clean", True
    Exit Sub
Wave2Err:
    RecordSuiteError "TestSuite_Wave2", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub

Private Sub VerifyButtonCustomDraw(ByVal Btn As Object, ByVal LabelName As String)
    Const WM_NOTIFY As Long = &H4E
    Const NM_CUSTOMDRAW As Long = -12
    Const CDDS_PREPAINT As Long = &H1
    Const CDRF_DODEFAULT As Long = &H0
    Const CDRF_SKIPDEFAULT As Long = &H4

    Dim hDCScreen As Long, hMemDC As Long, hBmp As Long, hOldBmp As Long
    Dim nmcd As TB_NMCUSTOMDRAW
    Dim ret As Long

    AssertTrue LabelName & " default UseThemeForeColor = False", (Btn.UseThemeForeColor = False)
    hDCScreen = GetDC(0&)
    hMemDC = CreateCompatibleDC(hDCScreen)
    hBmp = CreateCompatibleBitmap(hDCScreen, 120&, 30&)
    hOldBmp = SelectObject(hMemDC, hBmp)

    Btn.VisualStyles = True
    Btn.Style = vbButtonStandard
    Btn.ForeColor = vbRed
    nmcd.hdr.hWndFrom = Btn.hWnd
    nmcd.hdr.Code = NM_CUSTOMDRAW
    nmcd.dwDrawStage = CDDS_PREPAINT
    nmcd.hDC = hMemDC
    nmcd.RC.Right = 120&
    nmcd.RC.Bottom = 30&

    ret = SendMessageW(Btn.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmcd))
    AssertEqualLong LabelName & " NM_CUSTOMDRAW returns CDRF_SKIPDEFAULT when ForeColor<>vbButtonText", ret, CDRF_SKIPDEFAULT

    Btn.UseThemeForeColor = True
    ret = SendMessageW(Btn.hWndUserControl, WM_NOTIFY, 0&, VarPtr(nmcd))
    AssertEqualLong LabelName & " NM_CUSTOMDRAW returns CDRF_DODEFAULT when UseThemeForeColor=True", ret, CDRF_DODEFAULT

    Btn.UseThemeForeColor = False
    Btn.ForeColor = vbButtonText

    SelectObject hMemDC, hOldBmp
    DeleteObject hBmp
    DeleteDC hMemDC
    ReleaseDC 0&, hDCScreen
End Sub
