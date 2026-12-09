Attribute VB_Name = "modTestsWave7"
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As Long, ByVal lpClassName As Long, ByVal nMaxCount As Long) As Long
Private Declare Function InvalidateRect Lib "user32" (ByVal hWnd As Long, ByVal lpRect As Long, ByVal bErase As Long) As Long
Private Declare Function UpdateWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

Private Const WM_SETCURSOR As Long = &H20
Private Const WM_NOTIFY As Long = &H4E
Private Const WM_DRAWITEM As Long = &H2B
Private Const WM_STYLECHANGED As Long = &H7D
Private Const IDC_ARROW As Long = 32512

Public Sub TestSuite_Wave7()
    On Error GoTo ErrHandler
    Dim SavedPanels As SbrPanels
    Dim SavedPanel As SbrPanel
    Dim PostErr As Long
    LogLine vbNullString
    LogLine "--- Suite 11: Wave 7 Controls (StatusBar & RichTextBox) ---"

    Load frmWave7
    frmWave7.Show
    DoEvents

    Call TestStatusBar
    Call TestRichTextBox

    Set SavedPanels = frmWave7.StatusBar1.Panels
    Set SavedPanel = SavedPanels.Add(, "kPostUnload", "Bye")

    Unload frmWave7
    DoEvents
    AssertEqualLong "StatusBar detached post-unload Panel.Index = 0", SavedPanel.Index, 0&
    On Error Resume Next
    Err.Clear
    SavedPanel.Text = "NoCrash"
    SavedPanel.Key = "NoCrash"
    SavedPanel.Bevel = SbrPanelBevelRaised
    SavedPanels.Clear
    SavedPanels.Remove 1
    AssertTrue "StatusBar detached post-unload Panels.Add Is Nothing", (SavedPanels.Add(, "kAfter", "Nope") Is Nothing)
    PostErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "StatusBar detached post-unload ops no runtime error", PostErr, 0&
    Exit Sub
ErrHandler:
    RecordSuiteError "TestSuite_Wave7", Err.Number, Err.Description
    On Error Resume Next
    Unload frmWave7
End Sub

Private Sub TestStatusBar()
    Dim P As SbrPanel
    Dim PDetached As SbrPanel
    Dim ObjTag As Collection
    Dim ErrNum As Long
    Dim OldCount As Long
    Dim i As Long
    Dim ArrTag(0 To 1) As Long

    With frmWave7.StatusBar1
        AssertTrue "StatusBar hWnd created", (.hWnd <> 0)
        AssertEqualLong "StatusBar initial Panels.Count", .Panels.Count, 0&

        ' Invalid index & style guards before mutating
        On Error Resume Next
        Err.Clear
        .Panels.Add 5, "BadIdx", "Bad"
        ErrNum = Err.Number
        On Error GoTo 0
        AssertEqualLong "StatusBar Add out-of-bounds Err 35600", ErrNum, 35600&
        AssertEqualLong "StatusBar Count unchanged after bad Index", .Panels.Count, 0&

        On Error Resume Next
        Err.Clear
        .Panels.Add 0, "BadStyle", "Bad", 999
        ErrNum = Err.Number
        On Error GoTo 0
        AssertEqualLong "StatusBar Add invalid Style Err 380", ErrNum, 380&
        AssertEqualLong "StatusBar Count unchanged after bad Style", .Panels.Count, 0&

        ' Add panels and test duplicate-key collection-first guard
        Set P = .Panels.Add(, "kOne", "Ready " & ChrW(&H2713), SbrPanelStyleText)
        AssertEqualLong "StatusBar Add #1 Index", P.Index, 1&
        AssertEqualStr "StatusBar Add #1 Key", P.Key, "kOne"
        AssertEqualStr "StatusBar Add #1 Text", P.Text, "Ready " & ChrW(&H2713)

        On Error Resume Next
        Err.Clear
        .Panels.Add , "kOne", "Dup"
        ErrNum = Err.Number
        On Error GoTo 0
        AssertEqualLong "StatusBar Add duplicate key Err 457", ErrNum, 457&
        AssertEqualLong "StatusBar duplicate key does not desync Count", .Panels.Count, 1&

        ' Writable Panel.Key tests (same, case-change, rename, dup Err 457, empty)
        .Panels.Add , "kTwo", "CAPS", SbrPanelStyleCaps
        P.Key = "kOne"
        AssertEqualStr "StatusBar Panel.Key same key no-op", P.Key, "kOne"
        P.Key = "KONE"
        AssertEqualStr "StatusBar Panel.Key case-only rename", P.Key, "KONE"

        On Error Resume Next
        Err.Clear
        P.Key = "kTwo"
        ErrNum = Err.Number
        On Error GoTo 0
        AssertEqualLong "StatusBar Panel.Key duplicate Err 457", ErrNum, 457&
        AssertEqualStr "StatusBar Panel.Key preserved after dup error", P.Key, "KONE"

        P.Key = "kPrimary"
        AssertTrue "StatusBar Exists old key False", (.Panels.Exists("KONE") = False)
        AssertTrue "StatusBar Exists new key True", (.Panels.Exists("kPrimary") = True)
        P.Key = vbNullString
        AssertEqualStr "StatusBar Panel.Key cleared to empty", P.Key, vbNullString
        P.Key = "kOne"
        AssertEqualLong "StatusBar Panel.Index after Key clear+set", .Panels("kOne").Index, 1&

        ' Panel properties & AutoSizeContent / Bevel / Alignment / Bold / Visible
        P.AutoSize = SbrPanelAutoSizeContent
        P.Bevel = SbrPanelBevelRaised
        P.Alignment = SbrPanelAlignmentCenter
        P.ToolTipText = "Tip " & ChrW(&H3A9)
        P.ForeColor = vbBlue
        P.MinWidth = 300
        P.Bold = True
        P.Text = "VeryLongContentPanelText1234567890"
        AssertEqualLong "StatusBar Panel Bevel", P.Bevel, CLng(SbrPanelBevelRaised)
        AssertEqualLong "StatusBar Panel AutoSize", P.AutoSize, CLng(SbrPanelAutoSizeContent)
        AssertEqualLong "StatusBar Panel Alignment", P.Alignment, CLng(SbrPanelAlignmentCenter)
        AssertEqualStr "StatusBar Panel ToolTipText", P.ToolTipText, "Tip " & ChrW(&H3A9)
        AssertEqualLong "StatusBar Panel ForeColor", CLng(P.ForeColor), CLng(vbBlue)
        AssertTrue "StatusBar Panel Bold=True", P.Bold
        AssertTrue "StatusBar Content AutoSize grew Width > MinWidth", (P.Width > P.MinWidth)
        AssertEqualStr "StatusBar Panel default Text property", CStr(.Panels(1)), .Panels(1).Text

        ' Object Tag & circular reference check
        Set ObjTag = New Collection
        ObjTag.Add "PanelItem"
        Set P.Tag = ObjTag
        AssertTrue "StatusBar Panel Object Tag preserved", (IsObject(P.Tag) And P.Tag.Count = 1)

        On Error Resume Next
        Err.Clear
        Set P.Tag = frmWave7.StatusBar1
        ErrNum = Err.Number
        On Error GoTo 0
        AssertEqualLong "StatusBar Panel circular Tag Err 35700", ErrNum, 35700&

        ' Detached panel Remove zeroes Index and stops mutating active bar
        Set PDetached = .Panels.Add(1, "kDetached", "Temp")
        AssertEqualLong "StatusBar inserted at 1 Index", PDetached.Index, 1&
        AssertEqualLong "StatusBar shifted kOne Index", P.Index, 2&
        .Panels.Remove 1
        AssertEqualLong "StatusBar detached Panel.Index = 0", PDetached.Index, 0&
        AssertEqualLong "StatusBar restored kOne Index = 1", P.Index, 1&
        PDetached.Text = "ShouldNotCrashOrMutate"
        AssertEqualStr "StatusBar detached write leaves panel #1 intact", P.Text, "VeryLongContentPanelText1234567890"

        ' HitTest in Normal vs Simple mode
        AssertTrue "StatusBar HitTest in Normal mode hits panel 1", (Not .HitTest(P.Left + 60, 60) Is Nothing)

        OldCount = frmWave7.SbrStyleChangeCount
        .Style = SbrStyleSimple
        .SimpleText = "Simple " & ChrW(&H2605)
        AssertEqualLong "StatusBar Style=Simple", .Style, CLng(SbrStyleSimple)
        AssertEqualStr "StatusBar SimpleText Unicode", .SimpleText, "Simple " & ChrW(&H2605)
        AssertTrue "StatusBar Simple HitTest returns Nothing", (.HitTest(P.Left + 60, 60) Is Nothing)

        .Style = SbrStyleNormal
        AssertEqualLong "StatusBar Style=Normal restored", .Style, CLng(SbrStyleNormal)

        ' Recreate via AllowSizeGrip preserves panel count and properties
        .AllowSizeGrip = False
        AssertEqualLong "StatusBar AllowSizeGrip=False keeps panel count", .Panels.Count, 2&
        AssertEqualStr "StatusBar AllowSizeGrip=False keeps panel text", .Panels(1).Text, "VeryLongContentPanelText1234567890"
        .AllowSizeGrip = True

        ' NULL lParam safety on WM_NOTIFY and WM_DRAWITEM + 0-panel repaint safety
        SendMessageW .hWndUserControl, WM_NOTIFY, 0&, 0&
        SendMessageW .hWndUserControl, WM_DRAWITEM, 0&, 0&
        .Panels.Clear
        InvalidateRect .hWnd, 0&, 1&
        UpdateWindow .hWnd
        AssertTrue "StatusBar NULL lParam + 0-panel repaint safe", True

        ' Wave A5 StatusBar regressions
        On Error Resume Next
        Err.Clear
        PDetached.Key = "shouldNoOp"
        PDetached.MinWidth = -1
        ErrNum = Err.Number
        On Error GoTo 0
        AssertEqualLong "StatusBar detached Panel Key/MinWidth no-op Err=0", ErrNum, 0&

        SetCursor LoadCursorW(0&, IDC_ARROW)
        .MousePointer = vbCustom
        Set .MouseIcon = New StdPicture
        SendMessageW .hWnd, WM_SETCURSOR, .hWnd, 1&
        AssertTrue "StatusBar empty MouseIcon keeps non-zero cursor", (GetCursor() <> 0)
        .MousePointer = vbDefault
        Set .MouseIcon = Nothing

        .Style = SbrStyleSimple
        .SimpleText = "KeepSimple"
        OldCount = frmWave7.SbrStyleChangeCount
        .AllowSizeGrip = False
        .AllowSizeGrip = True
        AssertEqualLong "StatusBar ReCreate no spurious StyleChange", frmWave7.SbrStyleChangeCount, OldCount
        AssertEqualStr "StatusBar ReCreate preserves SimpleText", .SimpleText, "KeepSimple"
        .Style = SbrStyleNormal

        For i = 1 To 257
            .Panels.Add , , "P" & CStr(i)
        Next i
        .Panels(1).Bevel = SbrPanelBevelRaised
        .SimpleText = "IntactSimple"
        InvalidateRect .hWnd, 0&, 1&
        UpdateWindow .hWnd
        .Style = SbrStyleSimple
        InvalidateRect .hWnd, 0&, 1&
        UpdateWindow .hWnd
        AssertEqualStr "StatusBar 257 panels leaves SimpleText intact", .SimpleText, "IntactSimple"
        .Style = SbrStyleNormal
        AssertEqualLong "StatusBar 257 panels leaves Panel(1).Bevel intact", CLng(.Panels(1).Bevel), CLng(SbrPanelBevelRaised)
        .Panels.Clear

        Set P = .Panels.Add(, "kTag", "TagPanel")
        P.Tag = Null
        AssertTrue "StatusBar Panel Null Tag preserved", IsNull(P.Tag)
        ArrTag(0) = 1: ArrTag(1) = 2
        P.Tag = ArrTag
        AssertTrue "StatusBar Panel array Tag preserved", IsArray(P.Tag)
        .Panels.Clear
    End With
End Sub

Private Sub TestRichTextBox()
    Dim strClass As String
    Dim lngLen As Long
    Dim strTmpRtf As String
    Dim strTmpTxt As String
    Dim strTmpUni As String
    Dim strRelFile As String
    Dim strBig As String
    Dim strUnicode As String
    Dim strMulti As String
    Dim ErrNum As Long
    Dim OldChangeCount As Long
    Dim OldKdCount As Long
    Dim OldKuCount As Long

    With frmWave7.RichTextBox1
        AssertTrue "RichTextBox hWnd created", (.hWnd <> 0)
        strClass = String$(64, vbNullChar)
        lngLen = GetClassNameW(.hWnd, StrPtr(strClass), 64)
        If lngLen > 0 Then strClass = Left$(strClass, lngLen) Else strClass = vbNullString
        AssertTrue "RichTextBox class RichEdit20W/RichEdit50W (" & strClass & ")", (UCase$(strClass) = "RICHEDIT50W" Or UCase$(strClass) = "RICHEDIT20W")
        AssertTrue "RichTextBox MultiLine default True", (.MultiLine = True)
        AssertEqualStr "RichTextBox empty PasswordChar = vbNullString", .PasswordChar, vbNullString

        ' Core .Text / .TextLength / .SelStart = Len(.Text) / .AppendText tests
        strUnicode = "Hello " & ChrW(&H3A9) & ChrW(&H2605) & " World"
        .Text = strUnicode
        AssertEqualStr "RichTextBox Unicode Text round-trip", .Text, strUnicode
        AssertTrue "RichTextBox Setting .Text resets Modified = False", (.Modified = False)
        .SelStart = Len(.Text)
        AssertEqualLong "RichTextBox SelStart = Len(Text) single-line", .SelStart, Len(strUnicode)

        .AppendText "!", False, False
        AssertEqualStr "RichTextBox AppendText after SelStart = Len(Text)", .Text, strUnicode & "!"

        ' Literal RTF control string via .Text stays plain text
        .Text = "{\rtf1 literal}"
        .SelStart = Len(.Text)
        AssertEqualStr "RichTextBox literal RTF via .Text", .Text, "{\rtf1 literal}"
        AssertEqualLong "RichTextBox literal RTF SelStart = Len(Text)", .SelStart, Len("{\rtf1 literal}")

        ' Multi-line CRLF consistency: SelStart = Len(.Text) vs TextLength + SelText
        strMulti = "Line1" & vbCrLf & "Line2 " & ChrW(&H3B1) & vbCrLf & "Line3"
        .Text = strMulti
        AssertEqualStr "RichTextBox MultiLine Text preserves vbCrLf", .Text, strMulti
        .SelStart = Len(.Text)
        AssertEqualLong "RichTextBox SelStart = Len(Text) multi-line clamps to TextLength", .SelStart, .TextLength
        .SelStart = Len(.Text)
        .SelText = vbCrLf & "Line4"
        AssertEqualStr "RichTextBox SelText append at end adds Line4", .Text, strMulti & vbCrLf & "Line4"

        .SelStart = 0
        .SelLength = Len(.Text)
        AssertEqualStr "RichTextBox SelText whole document preserves vbCrLf", .SelText, strMulti & vbCrLf & "Line4"
        .SelStart = 0
        .SelLength = 0
        AssertEqualStr "RichTextBox empty selection SelText = vbNullString", .SelText, vbNullString
        .SelText = vbNullString
        AssertEqualStr "RichTextBox SelText = vbNullString safe", .Text, strMulti & vbCrLf & "Line4"

        ' Line helpers
        AssertEqualLong "RichTextBox GetLineCount = 4", .GetLineCount, 4&
        AssertEqualStr "RichTextBox GetLine(2)", .GetLine(2), "Line2 " & ChrW(&H3B1)
        AssertEqualLong "RichTextBox GetLineFromChar(0) = 1", .GetLineFromChar(0), 1&

        ' >64 KB text (70,000 chars) + SelStart = Len(.Text) without MaxLength=0 cap
        strBig = String$(70000, "A")
        .Text = strBig
        AssertEqualLong "RichTextBox >64KB Text length = 70000", Len(.Text), 70000&
        .SelStart = Len(.Text)
        AssertEqualLong "RichTextBox >64KB SelStart = Len(Text)", .SelStart, 70000&
        .SelText = "END"
        AssertEqualLong "RichTextBox >64KB after SelText = 70003", Len(.Text), 70003&

        ' Re-entrant streaming inside Change event
        frmWave7.RtbReenterTextLen = 0
        frmWave7.RtbReenterRtfLen = 0
        frmWave7.RtbReenterMode = True
        .Text = "Outer1"
        .SelStart = 0
        .SelText = "Outer2_"
        frmWave7.RtbReenterMode = False
        AssertEqualLong "RichTextBox re-entrant Change Text len", frmWave7.RtbReenterTextLen, Len("Outer2_Outer1")
        AssertTrue "RichTextBox re-entrant Change TextRTF non-empty", (frmWave7.RtbReenterRtfLen > 10)
        AssertEqualLong "RichTextBox re-entrant Change moved SelStart to end", .SelStart, Len("Outer2_Outer1")

        ' RTF formatting round-trips
        .Text = "FormatTest Word"
        .SelStart = 0
        .SelLength = 10
        .SelBold = True
        .SelItalic = True
        .SelUnderline = True
        .SelStrikethru = True
        .SelColor = vbRed
        .SelBkColor = vbYellow
        .SelFontName = "Courier New"
        .SelFontSize = 14
        .SelAlignment = RtfSelAlignmentCenter
        .SelBullet = True
        .SelIndent = 120
        .SelVisible = True
        .AutoURLDetect = False
        .SelLink = True
        .SelTabCount = 2
        .SelTabs(0) = 300
        .SelTabs(1) = 600
        AssertTrue "RichTextBox SelBold True", (.SelBold = True)
        AssertTrue "RichTextBox SelItalic True", (.SelItalic = True)
        AssertTrue "RichTextBox SelUnderline True", (.SelUnderline = True)
        AssertTrue "RichTextBox SelStrikethru True", (.SelStrikethru = True)
        AssertEqualLong "RichTextBox SelColor vbRed", CLng(.SelColor), CLng(vbRed)
        AssertEqualLong "RichTextBox SelBkColor vbYellow", CLng(.SelBkColor), CLng(vbYellow)
        AssertEqualStr "RichTextBox SelFontName", CStr(.SelFontName), "Courier New"
        AssertEqualLong "RichTextBox SelAlignment Center", CLng(.SelAlignment), CLng(RtfSelAlignmentCenter)
        AssertTrue "RichTextBox SelBullet True", (.SelBullet = True)
        AssertTrue "RichTextBox SelLink True (AutoURLDetect=False)", (.SelLink = True)
        .AutoURLDetect = True
        AssertEqualLong "RichTextBox SelTabCount = 2", CLng(.SelTabCount), 2&
        AssertTrue "RichTextBox SelRTF contains rtf header", (InStr(1, .SelRTF, "{\rtf") > 0)

        ' 32+ char SelFontName NUL-room truncation check (no crash)
        .SelFontName = String$(40, "X")
        AssertTrue "RichTextBox 40-char SelFontName safe", True

        ' SelProtected + EN_PROTECTED block & allow check
        .SelProtected = True
        AssertTrue "RichTextBox SelProtected True", (.SelProtected = True)
        frmWave7.RtbProtectedEventCount = 0
        frmWave7.RtbAllowProtected = False
        .SelText = "Blocked"
        AssertTrue "RichTextBox ModifyProtected event fired", (frmWave7.RtbProtectedEventCount > 0)
        AssertEqualStr "RichTextBox protected text blocked modification", Left$(.Text, 10), "FormatTest"
        frmWave7.RtbAllowProtected = True
        .SelProtected = False
        frmWave7.RtbAllowProtected = False

        ' Find tests
        .Text = "Alpha Beta alpha Gamma"
        AssertEqualLong "RichTextBox Find case-sensitive", .Find("Beta", 0, -1, RtfFindOptionMatchCase Or RtfFindOptionNoHighlight), 6&
        AssertEqualLong "RichTextBox Find reverse", .Find("Alpha", Len(.Text), 0, RtfFindOptionReverse Or RtfFindOptionNoHighlight), 11&
        AssertEqualLong "RichTextBox Find empty string -> -1", .Find("", 0, -1), -1&

        ' OverTypeMode programmatic toggle does not fire spurious KeyDown/KeyUp
        OldKdCount = frmWave7.RtbKeyDownCount
        OldKuCount = frmWave7.RtbKeyUpCount
        .AllowOverType = True
        .OverTypeMode = True
        AssertTrue "RichTextBox OverTypeMode True", (.OverTypeMode = True)
        AssertEqualLong "RichTextBox OverTypeMode no spurious KeyDown", frmWave7.RtbKeyDownCount, OldKdCount
        AssertEqualLong "RichTextBox OverTypeMode no spurious KeyUp", frmWave7.RtbKeyUpCount, OldKuCount
        .AllowOverType = False
        AssertTrue "RichTextBox AllowOverType=False clears OverTypeMode", (.OverTypeMode = False)

        On Error Resume Next
        Err.Clear
        .OverTypeMode = True
        ErrNum = Err.Number
        On Error GoTo 0
        AssertEqualLong "RichTextBox OverTypeMode=True rejected when disallowed Err 380", ErrNum, 380&

        ' ReCreate preservation (RightToLeft, ScrollBars) keeps Text/Modified/ZoomFactor & no spurious Change
        .Text = "Persist Across Recreate"
        .Modified = True
        .ZoomFactor = 1.5
        OldChangeCount = frmWave7.RtbChangeCount
        .ScrollBars = vbVertical
        AssertEqualStr "RichTextBox ScrollBars recreate keeps Text", .Text, "Persist Across Recreate"
        AssertTrue "RichTextBox ScrollBars recreate keeps Modified", (.Modified = True)
        AssertTrue "RichTextBox ScrollBars recreate keeps ZoomFactor ~1.5", (Abs(.ZoomFactor - 1.5) < 0.05)
        AssertEqualLong "RichTextBox ScrollBars recreate no spurious Change", frmWave7.RtbChangeCount, OldChangeCount

        .RightToLeft = True
        AssertEqualStr "RichTextBox RightToLeft=True preserves Text", .Text, "Persist Across Recreate"
        .RightToLeft = False
        .ZoomFactor = 1

        .BorderStyle = RtfBorderStyleNone
        AssertEqualLong "RichTextBox BorderStyle = RtfBorderStyleNone", .BorderStyle, RtfBorderStyleNone
        .BorderStyle = RtfBorderStyleFixedSingle
        AssertEqualLong "RichTextBox BorderStyle = RtfBorderStyleFixedSingle", .BorderStyle, RtfBorderStyleFixedSingle

        ' SaveFile / LoadFile / FileName tests (RTF, ANSI text, Unicode text, relative path)
        On Error GoTo FileCleanup
        strTmpRtf = App.Path & "\_wave7_tmp.rtf"
        strTmpTxt = App.Path & "\_wave7_tmp.txt"
        strTmpUni = App.Path & "\_wave7_tmpu.txt"
        strRelFile = "_wave7_rel.txt"

        .Text = "SaveLoad " & ChrW(&H3A9)
        .SaveFile strTmpRtf, RtfLoadSaveFormatRTF
        .SaveFile strTmpUni, RtfLoadSaveFormatUnicodeText
        .SaveFile strTmpTxt, RtfLoadSaveFormatText
        .SaveFile strRelFile, RtfLoadSaveFormatUnicodeText

        .Text = ""
        .LoadFile strTmpRtf, RtfLoadSaveFormatRTF
        AssertEqualStr "RichTextBox Save/Load RTF round-trip", .Text, "SaveLoad " & ChrW(&H3A9)

        .Text = ""
        .LoadFile strTmpUni, RtfLoadSaveFormatUnicodeText
        AssertEqualStr "RichTextBox Save/Load Unicode BOM round-trip", .Text, "SaveLoad " & ChrW(&H3A9)

        .Text = ""
        .FileName = strTmpUni
        AssertEqualStr "RichTextBox FileName auto-detect Unicode", .Text, "SaveLoad " & ChrW(&H3A9)

        .Text = ""
        .LoadFile strRelFile, RtfLoadSaveFormatUnicodeText
        AssertEqualStr "RichTextBox relative path LoadFile works", .Text, "SaveLoad " & ChrW(&H3A9)

        On Error Resume Next
        Kill strTmpRtf
        Kill strTmpTxt
        Kill strTmpUni
        Kill strRelFile
        On Error GoTo 0
        GoTo AfterFiles

FileCleanup:
        RecordSuiteError "TestRichTextBox_Files", Err.Number, Err.Description
        On Error Resume Next
        If Len(strTmpRtf) > 0 Then Kill strTmpRtf
        If Len(strTmpTxt) > 0 Then Kill strTmpTxt
        If Len(strTmpUni) > 0 Then Kill strTmpUni
        If Len(strRelFile) > 0 Then Kill strRelFile
        On Error GoTo 0

AfterFiles:
        ' PlainText control check + MaxLength=10 enforcement
        AssertEqualLong "RichTextBoxPlain TextMode = PlainText", CLng(frmWave7.RichTextBoxPlain.TextMode), CLng(RtfTextModePlainText)
        frmWave7.RichTextBoxPlain.MaxLength = 10
        frmWave7.RichTextBoxPlain.Text = "1234567890"
        AssertEqualStr "RichTextBoxPlain MaxLength=10 text", frmWave7.RichTextBoxPlain.Text, "1234567890"

        ' NULL lParam safety on WM_NOTIFY and WM_STYLECHANGED
        SendMessageW .hWndUserControl, WM_NOTIFY, 0&, 0&
        SendMessageW .hWnd, WM_STYLECHANGED, 0&, 0&
        AssertTrue "RichTextBox NULL lParam notifications safe", True

        ' Wave A5 RichTextBox regressions
        On Error Resume Next
        Err.Clear
        .ScrollToLine 0
        ErrNum = Err.Number
        On Error GoTo 0
        AssertEqualLong "RichTextBox ScrollToLine(0) raises Err 380", ErrNum, 380&
        .ScrollToLine 1

        .LeftMargin = 150
        .RightMargin = 150
        AssertTrue "RichTextBox LeftMargin = 150 > 0", (.LeftMargin > 0)
        AssertTrue "RichTextBox RightMargin = 150 > 0", (.RightMargin > 0)
        .LeftMargin = -1
        AssertTrue "RichTextBox LeftMargin reset leaves RightMargin > 0", (.RightMargin > 0)
        .LeftMargin = 150
        .ScrollBars = vbHorizontal
        .ScrollBars = vbBoth
        AssertTrue "RichTextBox ReCreate preserves LeftMargin > 0", (.LeftMargin > 0)
        AssertTrue "RichTextBox ReCreate preserves RightMargin > 0", (.RightMargin > 0)
        .LeftMargin = -1
        .RightMargin = -1

        .BulletIndent = 240
        .Text = "BulletLine"
        .SelStart = 0
        .SelLength = 10
        .SelBullet = True
        .SelBullet = False
        AssertEqualLong "RichTextBox SelBullet = False resets SelHangingIndent = 0", CLng(.SelHangingIndent), 0&

        .Text = "HelloWorld"
        .SelStart = 2
        .SelLength = &H7FFFFFFF
        AssertTrue "RichTextBox SelLength=&H7FFFFFFF selects to end without overflow", (.SelLength >= 8&)
        AssertEqualStr "RichTextBox SelLength=&H7FFFFFFF SelText starts 'lloWorld'", Left$(.SelText, 8), "lloWorld"

        .AllowOverType = True
        .Locked = True
        .OverTypeMode = True
        AssertTrue "RichTextBox OverTypeMode=True while Locked=True", .OverTypeMode
        .OverTypeMode = False
        .Locked = False
        .AllowOverType = False

        SetCursor LoadCursorW(0&, IDC_ARROW)
        .MousePointer = vbCustom
        Set .MouseIcon = New StdPicture
        SendMessageW .hWnd, WM_SETCURSOR, .hWnd, 1&
        AssertTrue "RichTextBox empty MouseIcon keeps non-zero cursor", (GetCursor() <> 0)
        .MousePointer = vbDefault
        Set .MouseIcon = Nothing
    End With
End Sub
