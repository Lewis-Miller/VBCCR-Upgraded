Attribute VB_Name = "modTestsWave4"
Option Explicit

Private Type TB_NMHDR
    hWndFrom As Long
    IDFrom As Long
    Code As Long
End Type

Private Type TB_NMTTDISPINFO
    hdr As TB_NMHDR
    lpszText As Long
    szText(0 To ((80 * 2) - 1)) As Byte
    hInst As Long
    uFlags As Long
End Type

Private Type TB_SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Private Type TB_NMDAYSTATE
    hdr As TB_NMHDR
    stStart As TB_SYSTEMTIME
    cDayState As Long
    prgDayState As Long
End Type

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

Private Const WM_SETCURSOR As Long = &H20
Private Const IDC_ARROW As Long = 32512
Private Const WM_USER As Long = &H400
Private Const WM_NOTIFY As Long = &H4E
Private Const WM_KEYDOWN As Long = &H100
Private Const TBM_GETTOOLTIPS As Long = (WM_USER + 30)
Private Const TTN_FIRST As Long = (-520)
Private Const TTN_GETDISPINFOW As Long = (TTN_FIRST - 10)
Private Const MCN_FIRST As Long = (-750)
Private Const MCN_GETDAYSTATE As Long = (MCN_FIRST + 3)

Public Sub TestSuite_Wave4()
    On Error GoTo Wave4Err
    Dim f As frmWave4
    Dim lngBefore As Long
    Dim blnErr As Boolean
    Dim lngErr As Long
    Dim sngOrigLeft As Single
    Dim sngW As Single, sngH As Single
    Dim dtStart As Date, dtEnd As Date
    Dim hTT As Long
    Dim NMTTDI As TB_NMTTDISPINFO
    Dim strTip As String, lngLen As Long
    Dim NMDS As TB_NMDAYSTATE
    Dim lngFirstDayBits As Long

    LogLine vbNullString
    LogLine "--- Suite 8: Wave 4 Controls (MCIWnd, Slider, MonthView, DTPicker) ---"

    Set f = New frmWave4
    Load f
    f.Show
    DoEvents

    ' 1. MCIWnd
    AssertTrue "MCIWnd hWnd <> 0", (f.MCIWnd1.hWnd <> 0)
    AssertTrue "MCIWnd hWndUserControl <> 0", (f.MCIWnd1.hWndUserControl <> 0)
    f.MCIWnd1.Repeat = True
    f.MCIWnd1.Repeat = False
    f.MCIWnd1.TimerFreq = 250
    AssertEqualLong "MCIWnd.TimerFreq = 250", CLng(f.MCIWnd1.TimerFreq), 250&
    On Error Resume Next
    Err.Clear
    f.MCIWnd1.TimerFreq = 0
    blnErr = (Err.Number = 380)
    On Error GoTo Wave4Err
    AssertTrue "MCIWnd TimerFreq = 0 raises 380", blnErr

    f.MCIWnd1.Zoom = 200
    f.MCIWnd1.Zoom = 100
    On Error Resume Next
    Err.Clear
    f.MCIWnd1.Zoom = 0
    blnErr = (Err.Number = 380)
    On Error GoTo Wave4Err
    AssertTrue "MCIWnd Zoom = 0 raises 380", blnErr

    f.MCIWnd1.Caption = MciCaptionNamePosMode
    f.MCIWnd1.Caption = MciCaptionNone
    f.MCIWnd1.BorderStyle = CCBorderStyleSunken
    f.MCIWnd1.BorderStyle = CCBorderStyleSingle
    f.MCIWnd1.Playbar = False
    f.MCIWnd1.Playbar = True
    f.MCIWnd1.Menu = False
    f.MCIWnd1.Menu = True
    f.MCIWnd1.Record = True
    f.MCIWnd1.Record = False
    f.MCIWnd1.ErrorDlg = False
    f.MCIWnd1.AutoSizeWindow = False
    f.MCIWnd1.AutoSizeMovie = False
    AssertTrue "MCIWnd.StartPosition >= 0", (f.MCIWnd1.StartPosition >= 0)
    AssertTrue "MCIWnd.EndPosition >= 0", (f.MCIWnd1.EndPosition >= 0)
    AssertTrue "MCIWnd.Length >= 0", (f.MCIWnd1.Length >= 0)
    AssertTrue "MCIWnd.Position >= 0", (f.MCIWnd1.Position >= 0)
    AssertEqualStr "MCIWnd.FileName empty when closed", f.MCIWnd1.FileName, vbNullString
    AssertEqualStr "MCIWnd.Device empty when closed", f.MCIWnd1.Device, vbNullString
    AssertTrue "MCIWnd.ModeString readable", (Len(f.MCIWnd1.ModeString) >= 0)
    AssertTrue "MCIWnd.CommandReturn readable", (Len(f.MCIWnd1.CommandReturn) >= 0)
    AssertTrue "MCIWnd.ErrorString readable", (Len(f.MCIWnd1.ErrorString) >= 0)

    On Error Resume Next
    Err.Clear
    f.MCIWnd1.FileName = App.Path & "\nonexistent_wave4_media.avi"
    lngErr = Err.Number
    On Error GoTo Wave4Err
    AssertEqualLong "MCIWnd nonexistent FileName raises 53", lngErr, 53&

    f.MCIWnd1.VisualStyles = False
    f.MCIWnd1.VisualStyles = True
    f.MCIWnd1.BackColor = vbWindowBackground
    f.MCIWnd1.Enabled = False
    f.MCIWnd1.Enabled = True
    f.MCIWnd1.Refresh
    AssertTrue "MCIWnd styling and Refresh", True

    ' 2. Slider
    AssertTrue "Slider hWnd <> 0", (f.Slider1.hWnd <> 0)
    f.Slider1.Max = 50
    f.Slider1.Min = 10
    lngBefore = f.SldChanges
    f.Slider1 = 25
    AssertEqualLong "Slider default Value = 25", f.Slider1.Value, 25&
    AssertEqualLong "Slider Change fired", f.SldChanges, lngBefore + 1
    f.Slider1.Value = 5
    AssertEqualLong "Slider clamp to Min", f.Slider1.Value, 10&
    f.Slider1.Value = 99
    AssertEqualLong "Slider clamp to Max", f.Slider1.Value, 50&
    f.Slider1.TickFrequency = 5
    AssertEqualLong "Slider.TickFrequency = 5", f.Slider1.TickFrequency, 5&
    On Error Resume Next
    Err.Clear
    f.Slider1.TickFrequency = 0
    blnErr = (Err.Number = 380)
    On Error GoTo Wave4Err
    AssertTrue "Slider TickFrequency <= 0 raises 380", blnErr

    f.Slider1.SmallChange = 2
    f.Slider1.LargeChange = 10
    AssertEqualLong "Slider.SmallChange = 2", f.Slider1.SmallChange, 2&
    AssertEqualLong "Slider.LargeChange = 10", f.Slider1.LargeChange, 10&
    On Error Resume Next
    Err.Clear
    f.Slider1.SmallChange = -1
    blnErr = (Err.Number = 380)
    On Error GoTo Wave4Err
    AssertTrue "Slider negative SmallChange raises 380", blnErr
    On Error Resume Next
    Err.Clear
    f.Slider1.LargeChange = -2
    blnErr = (Err.Number = 380)
    On Error GoTo Wave4Err
    AssertTrue "Slider negative LargeChange raises 380", blnErr

    f.Slider1.Orientation = SldOrientationVertical
    f.Slider1.TipSide = SldTipSideBelowRight
    f.Slider1.Orientation = SldOrientationHorizontal
    f.Slider1.TickStyle = SldTickStyleBoth
    f.Slider1.SelectRange = True
    f.Slider1.SelStart = 15
    f.Slider1.SelLength = 25
    AssertEqualLong "Slider.SelStart = 15", f.Slider1.SelStart, 15&
    AssertEqualLong "Slider.SelLength = 25", f.Slider1.SelLength, 25&
    f.Slider1.Max = 30
    AssertEqualLong "Slider Max shrink clamps SelLength", f.Slider1.SelLength, 15&
    f.Slider1.Max = 50
    f.Slider1.ClearSel
    f.Slider1.Transparent = True
    f.Slider1.Transparent = False
    AssertEqualLong "Slider ClearSel + recreate preserves SelLength = 0", f.Slider1.SelLength, 0&
    f.Slider1.SelectRange = False
    AssertTrue "Slider.GetNumTicks > 0", (f.Slider1.GetNumTicks() > 0)
    AssertTrue "Slider.ThumbWidth > 0", (f.Slider1.ThumbWidth > 0)
    AssertTrue "Slider.ChannelWidth > 0", (f.Slider1.ChannelWidth > 0)
    f.Slider1.HideThumb = True
    f.Slider1.HideThumb = False
    f.Slider1.Reversed = True
    f.Slider1.Reversed = False
    f.Slider1.DrawMode = SldDrawModeOwnerDraw
    f.Slider1.DrawMode = SldDrawModeNormal
    SendMessageW f.Slider1.hWndUserControl, WM_NOTIFY, 0&, ByVal 0&
    AssertTrue "Slider WM_NOTIFY lParam = 0 safe", True

    hTT = SendMessageW(f.Slider1.hWnd, TBM_GETTOOLTIPS, 0&, ByVal 0&)
    AssertTrue "Slider TBM_GETTOOLTIPS <> 0", (hTT <> 0)
    If hTT <> 0 Then
        f.SldLongTip = True
        NMTTDI.hdr.hWndFrom = hTT
        NMTTDI.hdr.Code = TTN_GETDISPINFOW
        Dim sOrigTip As String
        sOrigTip = "25" & vbNullChar
        CopyMemory NMTTDI.szText(0), ByVal StrPtr(sOrigTip), LenB(sOrigTip)
        NMTTDI.lpszText = 0
        SendMessageW f.Slider1.hWndUserControl, WM_NOTIFY, 0&, NMTTDI
        f.SldLongTip = False
        AssertTrue "Slider TTN_GETDISPINFO lpszText <> 0", (NMTTDI.lpszText <> 0)
        If NMTTDI.lpszText <> 0 Then
            lngLen = lstrlenW(NMTTDI.lpszText)
            If lngLen > 0 Then
                strTip = String$(lngLen, vbNullChar)
                CopyMemory ByVal StrPtr(strTip), ByVal NMTTDI.lpszText, lngLen * 2
            End If
            AssertEqualLong "Slider long tooltip len = 110", lngLen, 110&
            AssertEqualStr "Slider long tooltip content intact", strTip, String$(110, "T")
        End If
    End If

    ' Wave A3 Slider regressions
    f.Slider1.Value = 30
    lngBefore = f.SldChanges
    f.Slider1.Transparent = True
    f.Slider1.Transparent = False
    f.Slider1.DrawMode = SldDrawModeOwnerDraw
    f.Slider1.DrawMode = SldDrawModeNormal
    AssertEqualLong "Slider ReCreate no spurious Change", f.SldChanges, lngBefore
    AssertEqualLong "Slider ReCreate preserves Value = 30", f.Slider1.Value, 30&

    f.Slider1.SelectRange = True
    f.Slider1.SelStart = 15
    On Error Resume Next
    Err.Clear
    f.Slider1.SelLength = &H7FFFFFFF
    blnErr = (Err.Number = 380)
    On Error GoTo Wave4Err
    AssertTrue "Slider SelLength overflow raises 380 not 6", blnErr

    f.Slider1.Min = 0
    f.Slider1.Max = 2000000000
    f.Slider1.SelStart = 0
    f.Slider1.SelLength = 1500000000
    f.Slider1.SelStart = 1000000000
    AssertEqualLong "Slider large range SelStart clamps SelLength without Err 6", f.Slider1.SelLength, 1000000000&
    f.Slider1.ClearSel
    f.Slider1.SelectRange = False
    f.Slider1.Max = 50
    f.Slider1.Min = 10

    lngBefore = f.SldChanges
    f.Slider1.SelStart = 25
    AssertEqualLong "Slider SelectRange=False SelStart updates Value", f.Slider1.Value, 25&
    AssertEqualLong "Slider SelectRange=False SelStart fires Change", f.SldChanges, lngBefore + 1

    SetCursor LoadCursorW(0&, IDC_ARROW)
    f.Slider1.MousePointer = vbCustom
    Set f.Slider1.MouseIcon = New StdPicture
    SendMessageW f.Slider1.hWnd, WM_SETCURSOR, f.Slider1.hWnd, ByVal 1&
    AssertTrue "Slider empty MouseIcon keeps non-zero cursor", (GetCursor() <> 0)
    f.Slider1.MousePointer = vbDefault
    Set f.Slider1.MouseIcon = Nothing

    sngOrigLeft = f.Slider1.Left
    f.Slider1.Transparent = True
    f.Slider1.Refresh
    DoEvents
    f.Slider1.Left = sngOrigLeft + 120
    f.Slider1.Refresh
    DoEvents
    AssertTrue "Slider Transparent move clean", (f.Slider1.hWnd <> 0)
    f.Slider1.Left = sngOrigLeft
    f.Slider1.Transparent = False

    ' 3. MonthView
    AssertTrue "MonthView hWnd <> 0", (f.MonthView1.hWnd <> 0)
    f.MonthView1.MinDate = DateSerial(2024, 1, 1)
    f.MonthView1.MaxDate = DateSerial(2026, 12, 31)
    lngBefore = f.MvwSelChanges
    f.MonthView1 = DateSerial(2025, 6, 15)
    AssertTrue "MonthView default Value = 2025-06-15", (f.MonthView1.Value = DateSerial(2025, 6, 15))
    AssertEqualLong "MonthView SelChange fired", f.MvwSelChanges, lngBefore + 1

    f.MonthView1.MaxDate = DateSerial(2025, 3, 10)
    AssertTrue "MonthView MaxDate clamps Value to MaxDate (not MinDate)", (f.MonthView1.Value = DateSerial(2025, 3, 10))
    f.MonthView1.MaxDate = DateSerial(2026, 12, 31)

    On Error Resume Next
    Err.Clear
    f.MonthView1.MinDate = DateSerial(2028, 1, 1)
    lngErr = Err.Number
    On Error GoTo Wave4Err
    AssertEqualLong "MonthView MinDate > MaxDate raises 35775", lngErr, 35775&

    On Error Resume Next
    Err.Clear
    f.MonthView1.MaxDate = DateSerial(2020, 1, 1)
    lngErr = Err.Number
    On Error GoTo Wave4Err
    AssertEqualLong "MonthView MaxDate < MinDate raises 35774", lngErr, 35774&

    f.MonthView1.Value = DateSerial(2025, 1, 31)
    f.MonthView1.Month = 2
    AssertEqualLong "MonthView Jan 31 -> Feb 2025 Month = 2", CLng(f.MonthView1.Month), 2&
    AssertEqualLong "MonthView Jan 31 -> Feb 2025 Day = 28", CLng(f.MonthView1.Day), 28&
    f.MonthView1.Value = DateSerial(2024, 1, 31)
    f.MonthView1.Month = 2
    AssertEqualLong "MonthView Jan 31 -> Feb 2024 Leap Day = 29", CLng(f.MonthView1.Day), 29&
    f.MonthView1.Year = 2025
    f.MonthView1.Day = 15
    AssertTrue "MonthView.Week >= 1", (f.MonthView1.Week >= 1)
    AssertEqualLong "MonthView.DayCount Feb 2025 = 28", f.MonthView1.DayCount, 28&
    AssertEqualLong "MonthView.DayOfWeek matches 0-based Win32", CLng(f.MonthView1.DayOfWeek), CLng(VBA.Weekday(f.MonthView1.Value) - 1)

    f.MonthView1.MultiSelect = True
    f.MonthView1.MaxSelCount = 10
    f.MonthView1.SetSelRange DateSerial(2025, 4, 1), DateSerial(2025, 4, 5)
    AssertTrue "MonthView.SelStart = 2025-04-01", (f.MonthView1.SelStart = DateSerial(2025, 4, 1))
    AssertTrue "MonthView.SelEnd = 2025-04-05", (f.MonthView1.SelEnd = DateSerial(2025, 4, 5))
    f.MonthView1.MultiSelect = False

    f.MonthView1.MonthColumns = 2
    AssertEqualLong "MonthView.CalendarCount = 2", CLng(f.MonthView1.CalendarCount), 2&
    f.MonthView1.MonthColumns = 1
    On Error Resume Next
    Err.Clear
    f.MonthView1.ComputeControlSize 0, 1, sngW, sngH
    lngErr = Err.Number
    On Error GoTo Wave4Err
    AssertEqualLong "MonthView ComputeControlSize(0, 1) raises 35776", lngErr, 35776&

    f.MonthView1.DayState = True
    f.MvwGetDayBoldCount = 0
    NMDS.hdr.hWndFrom = f.MonthView1.hWnd
    NMDS.hdr.Code = MCN_GETDAYSTATE
    NMDS.cDayState = 1
    NMDS.prgDayState = 0
    SendMessageW f.MonthView1.hWndUserControl, WM_NOTIFY, 0&, NMDS
    AssertTrue "MonthView MCN_GETDAYSTATE invokes GetDayBold", (f.MvwGetDayBoldCount > 0)
    AssertTrue "MonthView MCN_GETDAYSTATE prgDayState <> 0", (NMDS.prgDayState <> 0)
    If NMDS.prgDayState <> 0 Then
        CopyMemory lngFirstDayBits, ByVal NMDS.prgDayState, 4&
        AssertEqualLong "MonthView DayState(1) persisted bit 0", (lngFirstDayBits And 1&), 1&
    End If

    f.MonthView1.ShowToday = False
    f.MonthView1.ShowToday = True
    f.MonthView1.ShowTodayCircle = False
    f.MonthView1.ShowWeekNumbers = True
    f.MonthView1.ShowTrailingDates = False
    f.MonthView1.ScrollRate = 2
    f.MonthView1.StartOfWeek = 1
    f.MonthView1.UseShortestDayNames = True
    f.MonthView1.Today = DateSerial(2025, 5, 1)
    AssertTrue "MonthView.GetMonthRange >= 1", (f.MonthView1.GetMonthRange(False, dtStart, dtEnd) >= 1)
    AssertTrue "MonthView.HitTest >= 0", (f.MonthView1.HitTest(0, 0) >= 0)
    f.MonthView1.BackColor = vbWindowBackground
    f.MonthView1.ForeColor = vbButtonText
    f.MonthView1.TitleBackColor = vbActiveTitleBar
    f.MonthView1.Font.Bold = True
    SendMessageW f.MonthView1.hWndUserControl, WM_NOTIFY, 0&, ByVal 0&
    AssertTrue "MonthView WM_NOTIFY lParam = 0 safe", True

    ' 4. DTPicker
    AssertTrue "DTPicker hWnd <> 0", (f.DTPicker1.hWnd <> 0)
    f.DTPicker1.MinDate = DateSerial(2024, 1, 1)
    f.DTPicker1.MaxDate = DateSerial(2026, 12, 31)
    lngBefore = f.DtpChanges
    f.DTPicker1 = DateSerial(2025, 7, 20) + TimeSerial(14, 30, 45)
    AssertTrue "DTPicker default Value set", (f.DTPicker1.Value = DateSerial(2025, 7, 20) + TimeSerial(14, 30, 45))
    AssertEqualLong "DTPicker Change fired", f.DtpChanges, lngBefore + 1

    f.DTPicker1.MaxDate = DateSerial(2025, 4, 5)
    AssertTrue "DTPicker MaxDate clamps Value to MaxDate (not MinDate)", (f.DTPicker1.Value = DateSerial(2025, 4, 5))
    f.DTPicker1.MaxDate = DateSerial(2026, 12, 31)

    f.DTPicker1.Value = DateSerial(2025, 1, 31) + TimeSerial(8, 15, 30)
    f.DTPicker1.Month = 2
    AssertEqualLong "DTPicker Jan 31 -> Feb 2025 Month = 2", CLng(f.DTPicker1.Month), 2&
    AssertEqualLong "DTPicker Jan 31 -> Feb 2025 Day = 28", CLng(f.DTPicker1.Day), 28&
    AssertEqualLong "DTPicker Hour preserved", CLng(f.DTPicker1.Hour), 8&
    AssertEqualLong "DTPicker Minute preserved", CLng(f.DTPicker1.Minute), 15&
    AssertEqualLong "DTPicker Second preserved", CLng(f.DTPicker1.Second), 30&

    f.DTPicker1.CheckBox = False
    On Error Resume Next
    Err.Clear
    f.DTPicker1.Value = Null
    lngErr = Err.Number
    On Error GoTo Wave4Err
    AssertEqualLong "DTPicker Value = Null with CheckBox = False raises 35787", lngErr, 35787&

    SendMessageW f.DTPicker1.hWnd, WM_KEYDOWN, CLng(vbKeySpace), ByVal 0&
    AssertTrue "DTPicker Space key with CheckBox = False safe", f.DTPicker1.Selected

    f.DTPicker1.CheckBox = True
    f.DTPicker1.Value = Null
    AssertTrue "DTPicker Value = Null with CheckBox = True", IsNull(f.DTPicker1.Value)
    AssertTrue "DTPicker Selected = False when Null", (f.DTPicker1.Selected = False)
    AssertTrue "DTPicker DayCount = Null when Null (no Err 94)", IsNull(f.DTPicker1.DayCount)
    f.DTPicker1.Selected = True
    AssertTrue "DTPicker Selected = True restores valid date", f.DTPicker1.Selected

    f.DTPicker1.Format = DtpFormatLongDate
    f.DTPicker1.Format = DtpFormatTime
    f.DTPicker1.Format = DtpFormatCustom
    f.DTPicker1.CustomFormat = "yyyy-MM-dd XXX"
    DoEvents
    f.DTPicker1.Format = DtpFormatShortDate
    f.DTPicker1.UpDown = True
    f.DTPicker1.UpDown = False
    f.DTPicker1.AllowUserInput = True
    f.DTPicker1.AllowUserInput = False
    f.DTPicker1.CalendarAlignment = CCLeftRightAlignmentRight
    f.DTPicker1.CalendarShowToday = False
    f.DTPicker1.CalendarShowTodayCircle = False
    f.DTPicker1.CalendarShowWeekNumbers = True
    f.DTPicker1.CalendarShowTrailingDates = False
    f.DTPicker1.CalendarDayState = True
    f.DTPicker1.CalendarFont.Bold = True
    f.DTPicker1.GetIdealSize sngW, sngH
    AssertTrue "DTPicker GetIdealSize > 0", (sngW > 0 And sngH > 0)
    SendMessageW f.DTPicker1.hWndUserControl, WM_NOTIFY, 0&, ByVal 0&
    AssertTrue "DTPicker WM_NOTIFY lParam = 0 safe", True

    Unload f
    Set f = Nothing
    AssertTrue "Wave 4 form Unload clean", True
    Exit Sub
Wave4Err:
    RecordSuiteError "TestSuite_Wave4", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
