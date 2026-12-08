Attribute VB_Name = "modTestsWave3"
Option Explicit

Private Type TB_NMHDR
    hWndFrom As Long
    IDFrom As Long
    Code As Long
End Type

Private Type TB_NMUPDOWN
    hdr As TB_NMHDR
    iPos As Long
    iDelta As Long
End Type

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

Private Const WM_SETCURSOR As Long = &H20
Private Const WM_CHAR As Long = &H102
Private Const WM_NOTIFY As Long = &H4E
Private Const IDC_ARROW As Long = 32512
Private Const WM_USER As Long = &H400
Private Const UDN_FIRST As Long = (-721)
Private Const UDN_DELTAPOS As Long = (UDN_FIRST - 1)
Private Const IPM_SETRANGE As Long = (WM_USER + 103)
Private Const IPM_ISBLANK As Long = (WM_USER + 105)

Public Sub TestSuite_Wave3()
    On Error GoTo Wave3Err
    Dim f As frmWave3
    Dim lngBefore As Long
    Dim blnErr380 As Boolean
    Dim NMUD As TB_NMUPDOWN
    Dim lngRet As Long
    Dim sUni As String
    Dim sngW As Single
    Dim sngH As Single
    Dim sngOrigLeft As Single
    Dim oLink As LlbLink
    Dim lngCount As Long

    LogLine vbNullString
    LogLine "--- Suite 7: Wave 3 Controls (UpDown, IPAddress, SpinBox, TextBoxW, LinkLabel) ---"

    sUni = "Test " & ChrW$(&H2603)

    Set f = New frmWave3
    Load f
    f.Show
    DoEvents

    ' 1. UpDown
    AssertTrue "UpDown hWnd <> 0", (f.UpDown1.hWnd <> 0)
    f.UpDown1.Min = 10
    f.UpDown1.Max = 100
    f.UpDown1.Increment = 5
    AssertEqualLong "UpDown.Increment = 5", f.UpDown1.Increment, 5&
    On Error Resume Next
    Err.Clear
    f.UpDown1.Increment = -1
    blnErr380 = (Err.Number = 380)
    On Error GoTo Wave3Err
    AssertTrue "UpDown negative Increment raises 380", blnErr380
    lngBefore = f.UdnChanges
    f.UpDown1 = 25
    AssertEqualLong "UpDown default Value = 25", f.UpDown1.Value, 25&
    AssertEqualLong "UpDown Change fired", f.UdnChanges, lngBefore + 1
    f.UpDown1.Value = 5
    AssertEqualLong "UpDown clamp to Min (10)", f.UpDown1.Value, 10&
    f.UpDown1.Value = 500
    AssertEqualLong "UpDown clamp to Max (100)", f.UpDown1.Value, 100&

    f.UpDown1.BuddyControl = f.txtBuddy
    f.UpDown1.BuddyProperty = "Text"
    AssertTrue "UpDown.SyncBuddy = True", f.UpDown1.SyncBuddy
    f.UpDown1.Max = 2000
    f.UpDown1.ThousandsSeparator = False
    f.UpDown1.NumberStyle = UdnNumberStyleDecimal
    f.UpDown1.Value = 1234
    AssertEqualStr "UpDown decimal buddy sync", f.txtBuddy.Text, "1234"
    f.UpDown1.NumberStyle = UdnNumberStyleHexadecimal
    f.UpDown1.Value = 255
    AssertEqualStr "UpDown hex buddy sync", f.txtBuddy.Text, "0x00FF"
    f.txtBuddy.Text = "not-a-number"
    f.UpDown1.SyncFromBuddy
    AssertEqualLong "UpDown SyncFromBuddy invalid text keeps Value", f.UpDown1.Value, 255&
    f.txtBuddy.Text = "0x0040"
    f.UpDown1.SyncFromBuddy
    AssertEqualLong "UpDown SyncFromBuddy valid hex parses 64", f.UpDown1.Value, 64&
    f.UpDown1.NumberStyle = UdnNumberStyleDecimal

    f.UpDown1.Wrap = True
    f.UpDown1.Orientation = UdnOrientationHorizontal
    AssertTrue "UpDown Buddy preserved across ReCreate", (Not f.UpDown1.BuddyControl Is Nothing)
    f.UpDown1.Orientation = UdnOrientationVertical

    NMUD.hdr.hWndFrom = f.UpDown1.hWnd
    NMUD.hdr.Code = UDN_DELTAPOS
    NMUD.iPos = 64
    NMUD.iDelta = 5
    f.UdnDeltaMode = 1
    lngBefore = f.UdnUpClicks
    lngRet = SendMessageW(f.UpDown1.hWndUserControl, WM_NOTIFY, 0&, NMUD)
    AssertEqualLong "UpDown BeforeChange ByRef Delta=2 writeback", NMUD.iDelta, 2&
    AssertEqualLong "UpDown BeforeChange UpClick fired", f.UdnUpClicks, lngBefore + 1
    NMUD.iDelta = -5
    f.UdnDeltaMode = 2
    lngBefore = f.UdnDownClicks
    lngRet = SendMessageW(f.UpDown1.hWndUserControl, WM_NOTIFY, 0&, NMUD)
    AssertEqualLong "UpDown BeforeChange Delta=0 cancels notify", lngRet, 1&
    AssertEqualLong "UpDown Delta=0 skips DownClick", f.UdnDownClicks, lngBefore
    f.UdnDeltaMode = 0

    ' 2. IPAddress
    AssertTrue "IPAddress hWnd <> 0", (f.IPAddress1.hWnd <> 0)
    AssertTrue "IPAddress hWndEdit(1..4) <> 0", (f.IPAddress1.hWndEdit(1) <> 0 And f.IPAddress1.hWndEdit(4) <> 0)
    lngBefore = f.IpaChanges
    f.IPAddress1 = "192.168.1.10"
    AssertEqualStr "IPAddress default Text round-trip", f.IPAddress1.Text, "192.168.1.10"
    AssertEqualLong "IPAddress Value = &HC0A8010A", f.IPAddress1.Value, &HC0A8010A
    AssertEqualLong "IPAddress Change fired", f.IpaChanges, lngBefore + 1
    f.IPAddress1.Value = &H0A000001
    AssertEqualStr "IPAddress Value Let updates Text", f.IPAddress1.Text, "10.0.0.1"
    f.IPAddress1.Max(1) = 10
    lngRet = SendMessageW(f.IPAddress1.hWnd, IPM_SETRANGE, 0&, ByVal MakeDWord(MakeWord(50, 100), 0))
    AssertEqualLong "IPAddress IPM_SETRANGE return 1", lngRet, 1&
    AssertEqualLong "IPAddress Min(1) = 50 after upward shift", CLng(f.IPAddress1.Min(1)), 50&
    AssertEqualLong "IPAddress Max(1) = 100 after upward shift", CLng(f.IPAddress1.Max(1)), 100&
    f.IPAddress1.Value = &HC8000001 ' octet 1 = 200 -> clamped to 100
    AssertEqualStr "IPAddress Value Let clamps octet 1 to Max", f.IPAddress1.Text, "100.0.0.1"
    f.IPAddress1.Min(1) = 0
    f.IPAddress1.Max(1) = 255
    f.IPAddress1.Text = vbNullString
    AssertEqualStr "IPAddress empty Text round-trip", f.IPAddress1.Text, vbNullString
    AssertEqualLong "IPAddress IPM_ISBLANK = 1", SendMessageW(f.IPAddress1.hWnd, IPM_ISBLANK, 0&, ByVal 0&), 1&
    f.IPAddress1.SelectedItem = 2
    AssertEqualLong "IPAddress SelectedItem = 2", CLng(f.IPAddress1.SelectedItem), 2&
    f.IPAddress1.Locked = True
    f.IPAddress1.Locked = False
    f.IPAddress1.BorderStyle = CCBorderStyleSingle
    f.IPAddress1.BorderStyle = CCBorderStyleSunken

    ' 3. SpinBox
    AssertTrue "SpinBox hWnd <> 0", (f.SpinBox1.hWnd <> 0)
    AssertTrue "SpinBox hWndEdit <> 0", (f.SpinBox1.hWndEdit <> 0)
    f.SpinBox1.Min = 0
    f.SpinBox1.Max = 5000
    lngBefore = f.SpbChanges
    f.SpinBox1 = 1000
    AssertEqualLong "SpinBox default Value = 1000", f.SpinBox1.Value, 1000&
    AssertEqualLong "SpinBox Change fired", f.SpbChanges, lngBefore + 1
    f.SpinBox1.Font.Bold = True
    f.SpinBox1.Font.Size = 11
    AssertTrue "SpinBox Font_FontChanged safe", f.SpinBox1.Font.Bold
    f.SpinBox1.Increment = 25
    On Error Resume Next
    Err.Clear
    f.SpinBox1.Increment = -5
    blnErr380 = (Err.Number = 380)
    On Error GoTo Wave3Err
    AssertTrue "SpinBox negative Increment raises 380", blnErr380
    f.SpinBox1.ThousandsSeparator = True
    DoEvents
    f.SpinBox1.ThousandsSeparator = False
    AssertEqualStr "SpinBox ThousandsSeparator=False reformats Text", f.SpinBox1.Text, "1000"
    f.SpinBox1.NumberStyle = SpbNumberStyleHexadecimal
    f.SpinBox1.Value = 255
    f.SpinBox1.ValidateText
    AssertEqualStr "SpinBox ValidateText preserves hex format", f.SpinBox1.Text, "0x00FF"
    f.SpinBox1.NumberStyle = SpbNumberStyleDecimal
    f.SpinBox1.Text = "1234"
    f.SpinBox1.SelStart = 1
    f.SpinBox1.SelLength = 2
    AssertEqualStr "SpinBox SelText = 23", f.SpinBox1.SelText, "23"
    f.SpinBox1.SelText = vbNullString
    AssertEqualStr "SpinBox empty SelText replace -> 14", f.SpinBox1.Text, "14"
    f.SpinBox1.Text = vbNullString
    AssertEqualStr "SpinBox empty Text round-trip", f.SpinBox1.Text, vbNullString
    f.SpinBox1.Wrap = True
    f.SpinBox1.Alignment = CCLeftRightAlignmentLeft
    f.SpinBox1.HideSelection = False
    f.SpinBox1.Value = 123
    AssertEqualLong "SpinBox Value preserved across ReCreate", f.SpinBox1.Value, 123&

    ' 4. TextBoxW
    AssertTrue "TextBoxW hWnd <> 0", (f.TextBoxW1.hWnd <> 0)
    AssertEqualStr "TextBoxW empty PasswordChar is vbNullString", f.TextBoxW1.PasswordChar, vbNullString
    AssertEqualLong "TextBoxW empty PasswordChar Len = 0", Len(f.TextBoxW1.PasswordChar), 0&
    f.TextBoxW1.PasswordChar = "*"
    AssertEqualStr "TextBoxW PasswordChar = *", f.TextBoxW1.PasswordChar, "*"
    f.TextBoxW1.PasswordChar = vbNullString
    AssertEqualStr "TextBoxW cleared PasswordChar = vbNullString", f.TextBoxW1.PasswordChar, vbNullString
    f.TextBoxW1.CueBanner = "Enter value"
    f.TextBoxW1.CueBanner = vbNullString
    f.TextBoxW1 = sUni
    AssertEqualStr "TextBoxW default Unicode Text round-trip", f.TextBoxW1.Text, sUni
    f.TextBoxW1.Text = vbNullString
    AssertEqualStr "TextBoxW empty Text round-trip", f.TextBoxW1.Text, vbNullString
    f.TextBoxW1.MultiLine = True
    f.TextBoxW1.ScrollBars = vbBoth
    f.TextBoxW1.Text = "Alpha " & ChrW$(&H2603) & vbCrLf & "Beta"
    AssertEqualLong "TextBoxW GetLineCount = 2", f.TextBoxW1.GetLineCount(), 2&
    AssertEqualStr "TextBoxW GetLine(1) Unicode", f.TextBoxW1.GetLine(1), "Alpha " & ChrW$(&H2603)
    AssertEqualStr "TextBoxW GetLine(2)", f.TextBoxW1.GetLine(2), "Beta"
    f.TextBoxW1.SelStart = 6
    f.TextBoxW1.SelLength = 1
    AssertEqualStr "TextBoxW SelText Unicode snowman", f.TextBoxW1.SelText, ChrW$(&H2603)
    f.TextBoxW1.SelText = "X"
    AssertTrue "TextBoxW CanUndo True", f.TextBoxW1.CanUndo()
    f.TextBoxW1.Undo
    f.TextBoxW1.MultiLine = False
    f.TextBoxW1.ShowBalloonTip "Hello", "Tip", TxtIconInfo
    f.TextBoxW1.HideBalloonTip
    f.TextBoxW1.LeftMargin = 60
    AssertTrue "TextBoxW LeftMargin > 0", (f.TextBoxW1.LeftMargin > 0)
    If ComCtlsSupportLevel() >= 2 Then
        f.TextBoxW1.NetAddressValidator = True
        f.TextBoxW1.NetAddressType = TxtNetAddressTypeAnyAddress
        f.TextBoxW1.Text = "192.168.1.10"
        f.TextBoxW1.ValidateNetAddress
        AssertEqualLong "TextBoxW NetAddress IPv4 format", CLng(f.TextBoxW1.NetAddressFormat), CLng(TxtNetAddressFormatIPv4)
        AssertEqualStr "TextBoxW NetAddress IPv4 string", f.TextBoxW1.NetAddressString, "192.168.1.10"
        f.TextBoxW1.Text = "2001:db8::a:b"
        f.TextBoxW1.ValidateNetAddress
        AssertEqualLong "TextBoxW NetAddress IPv6 format", CLng(f.TextBoxW1.NetAddressFormat), CLng(TxtNetAddressFormatIPv6)
        AssertEqualStr "TextBoxW NetAddress IPv6 string", f.TextBoxW1.NetAddressString, "2001:DB8:0:0:0:0:A:B"
        f.TextBoxW1.Text = "example.com"
        f.TextBoxW1.ValidateNetAddress
        AssertEqualLong "TextBoxW NetAddress DNS format", CLng(f.TextBoxW1.NetAddressFormat), CLng(TxtNetAddressFormatDNSName)
        AssertEqualStr "TextBoxW NetAddress DNS string", f.TextBoxW1.NetAddressString, "example.com"
        f.TextBoxW1.NetAddressValidator = False
    End If

    ' Wave A3 TextBoxW regressions
    SetCursor LoadCursorW(0&, IDC_ARROW)
    f.TextBoxW1.MousePointer = vbCustom
    Set f.TextBoxW1.MouseIcon = New StdPicture
    SendMessageW f.TextBoxW1.hWnd, WM_SETCURSOR, f.TextBoxW1.hWnd, ByVal 1&
    AssertTrue "TextBoxW empty MouseIcon keeps non-zero cursor", (GetCursor() <> 0)
    f.TextBoxW1.MousePointer = vbDefault
    Set f.TextBoxW1.MouseIcon = Nothing

    f.TextBoxW1.LeftMargin = 60
    f.TextBoxW1.Modified = True
    f.TextBoxW1.HideSelection = False
    AssertTrue "TextBoxW ReCreate preserves Modified = True", f.TextBoxW1.Modified
    AssertTrue "TextBoxW ReCreate preserves LeftMargin > 0", (f.TextBoxW1.LeftMargin > 0)
    f.TextBoxW1.HideSelection = True

    On Error Resume Next
    Err.Clear
    f.TextBoxW1.ScrollToLine 0
    blnErr380 = (Err.Number = 380)
    On Error GoTo Wave3Err
    AssertTrue "TextBoxW ScrollToLine(0) raises 380", blnErr380

    f.TextBoxW1.Text = "123"
    f.TextBoxW1.AllowOverType = True
    f.TextBoxW1.OverTypeMode = True
    f.TextBoxW1.AllowOnlyNumbers = True
    f.TextBoxW1.SelStart = 0
    f.TextBoxW1.SelLength = 0
    SendMessageW f.TextBoxW1.hWnd, WM_CHAR, Asc("a"), ByVal 1&
    AssertEqualStr "TextBoxW overtype AllowOnlyNumbers rejects alpha without delete", f.TextBoxW1.Text, "123"
    f.TextBoxW1.AllowOnlyNumbers = False
    f.TextBoxW1.Locked = True
    f.TextBoxW1.SelStart = 0
    f.TextBoxW1.SelLength = 0
    SendMessageW f.TextBoxW1.hWnd, WM_CHAR, Asc("a"), ByVal 1&
    AssertEqualLong "TextBoxW overtype Locked leaves SelLength = 0", f.TextBoxW1.SelLength, 0&
    AssertEqualStr "TextBoxW overtype Locked leaves Text intact", f.TextBoxW1.Text, "123"
    f.TextBoxW1.Locked = False
    f.TextBoxW1.OverTypeMode = False
    f.TextBoxW1.AllowOverType = False

    f.TextBoxW1.WantReturn = True
    f.TextBoxW1.MultiLine = True
    AssertTrue "TextBoxW WantReturn + MultiLine = True clean", f.TextBoxW1.MultiLine
    f.TextBoxW1.MultiLine = False
    f.TextBoxW1.WantReturn = False

    ' 5. LinkLabel
    AssertTrue "LinkLabel hWnd <> 0 (SysLink ComCtl v6)", (f.LinkLabel1.hWnd <> 0)
    f.LinkLabel1.Caption = "<a id=""l1"" href=""https://example.com"">One " & ChrW$(&H2603) & "</a> and <a id=""l2"" href=""https://example.org"">Two</a>"
    AssertEqualLong "LinkLabel Links.Count = 2", f.LinkLabel1.Links.Count, 2&
    lngCount = 0
    For Each oLink In f.LinkLabel1.Links
        lngCount = lngCount + 1
    Next oLink
    AssertEqualLong "LinkLabel For Each count = 2", lngCount, 2&
    AssertEqualStr "LinkLabel Links(1).URL", f.LinkLabel1.Links(1).URL, "https://example.com"
    AssertEqualStr "LinkLabel Links(1).IDName", f.LinkLabel1.Links(1).IDName, "l1"
    AssertEqualStr "LinkLabel Links(1).Caption Unicode", f.LinkLabel1.Links(1).Caption, "One " & ChrW$(&H2603)
    f.LinkLabel1.Links(2).Caption = "Updated"
    AssertEqualStr "LinkLabel Links(2).Caption set round-trip", f.LinkLabel1.Links(2).Caption, "Updated"
    f.LinkLabel1.Links(1).Visited = True
    AssertTrue "LinkLabel Links(1).Visited True", f.LinkLabel1.Links(1).Visited
    f.LinkLabel1.Links(1).Enabled = False
    AssertTrue "LinkLabel Links(1).Enabled False", (f.LinkLabel1.Links(1).Enabled = False)
    f.LinkLabel1.Links(1).Enabled = True
    f.LinkLabel1.Links(1).Selected = True
    AssertTrue "LinkLabel Links(1).Selected True", f.LinkLabel1.Links(1).Selected
    AssertTrue "LinkLabel GetIdealHeight > 0", (f.LinkLabel1.GetIdealHeight() > 0)
    f.LinkLabel1.GetIdealSize sngW, sngH
    AssertTrue "LinkLabel GetIdealSize > 0", (sngW > 0 And sngH > 0)
    f.LinkLabel1.ShowTips = True
    sngOrigLeft = f.LinkLabel1.Left
    f.LinkLabel1.Transparent = True
    f.LinkLabel1.Alignment = CCLeftRightAlignmentRight
    f.LinkLabel1.UseMnemonic = False
    f.LinkLabel1.Refresh
    DoEvents
    f.LinkLabel1.Left = sngOrigLeft + 120
    f.LinkLabel1.Refresh
    DoEvents
    AssertTrue "LinkLabel Transparent move clean", (f.LinkLabel1.hWnd <> 0)
    f.LinkLabel1.Left = sngOrigLeft
    f.LinkLabel1.Transparent = False
    f.LinkLabel1.Caption = "<a href=""x"">unclosed"
    AssertEqualLong "LinkLabel malformed unclosed tag -> Links.Count = 0", f.LinkLabel1.Links.Count, 0&
    f.LinkLabel1.Caption = vbNullString
    AssertEqualStr "LinkLabel empty Caption round-trip", f.LinkLabel1.Caption, vbNullString

    Unload f
    Set f = Nothing
    AssertTrue "Wave 3 form Unload clean", True
    Exit Sub
Wave3Err:
    RecordSuiteError "TestSuite_Wave3", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
