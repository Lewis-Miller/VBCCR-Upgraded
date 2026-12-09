Attribute VB_Name = "modTestsWave5"
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long

Private Const WM_SETCURSOR As Long = &H20
Private Const WM_DRAWITEM As Long = &H2B
Private Const WM_MEASUREITEM As Long = &H2C
Private Const LB_GETTEXT As Long = &H189
Private Const EM_GETLIMITTEXT As Long = &HD5
Private Const IDC_ARROW As Long = 32512

Public Sub TestSuite_Wave5()
    On Error GoTo Wave5Err
    Dim f As frmWave5
    Dim blnErr As Boolean
    Dim lngBefore As Long, lngBefore2 As Long
    Dim lngIdx As Long, lngRet As Long
    Dim colTmp As Collection
    Dim strBuf As String
    Dim sUni As String
    Dim lngOrigCount As Long
    Dim sFontA As String, sFontB As String, sTmp As String
    Dim vSaved As Variant
    Dim i As Long, j As Long, blnDup As Boolean

    LogLine vbNullString
    LogLine "--- Suite 9: Wave 5 Controls (ListBoxW, ComboBoxW, VirtualCombo, FontCombo) ---"

    Set f = New frmWave5
    Load f
    f.Show
    DoEvents

    sUni = "Uni-" & ChrW$(&H3B1) & ChrW$(&H3B2)

    ' 1. ListBoxW
    AssertTrue "ListBoxW hWnd <> 0", (f.ListBoxW1.hWnd <> 0)
    AssertTrue "ListBoxW hWndUserControl <> 0", (f.ListBoxW1.hWndUserControl <> 0)
    AssertEqualLong "ListBoxW default BackColor = vbWindowBackground", f.ListBoxW1.BackColor, vbWindowBackground
    AssertEqualLong "ListBoxW default ForeColor = vbWindowText", f.ListBoxW1.ForeColor, vbWindowText
    AssertEqualLong "ListBoxW initial ListIndex = -1", f.ListBoxW1.ListIndex, -1&
    AssertTrue "ListBoxW SelectedIndices never Nothing", (Not f.ListBoxW1.SelectedIndices Is Nothing)
    AssertTrue "ListBoxW CheckedIndices never Nothing", (Not f.ListBoxW1.CheckedIndices Is Nothing)

    f.ListBoxW1.AddItem "Charlie"
    f.ListBoxW1.ItemData(0) = 30
    f.ListBoxW1.AddItem "Alpha"
    f.ListBoxW1.ItemData(1) = 10
    f.ListBoxW1.AddItem sUni
    f.ListBoxW1.ItemData(2) = 20
    f.ListBoxW1.AddItem vbNullString
    f.ListBoxW1.ItemData(3) = 40
    AssertEqualLong "ListBoxW.ListCount = 4", f.ListBoxW1.ListCount, 4&
    AssertEqualLong "ListBoxW.NewIndex = 3", f.ListBoxW1.NewIndex, 3&
    AssertEqualStr "ListBoxW Unicode List(2)", f.ListBoxW1.List(2), sUni
    AssertEqualStr "ListBoxW empty List(3)", f.ListBoxW1.List(3), vbNullString
    AssertEqualLong "ListBoxW.FindItem exact", f.ListBoxW1.FindItem("Alpha"), 1&
    AssertEqualLong "ListBoxW.FindItem empty string", f.ListBoxW1.FindItem(vbNullString), 3&

    f.ListBoxW1.ListIndex = 1
    AssertEqualStr "ListBoxW.Text = Alpha", f.ListBoxW1.Text, "Alpha"
    lngBefore = f.LstClicks
    f.ListBoxW1.List(1) = "Beta"
    AssertEqualStr "ListBoxW.List Let updated item", f.ListBoxW1.List(1), "Beta"
    AssertEqualLong "ListBoxW.List Let preserves ItemData", f.ListBoxW1.ItemData(1), 10&
    AssertEqualLong "ListBoxW.List Let preserves ListIndex", f.ListBoxW1.ListIndex, 1&
    AssertEqualLong "ListBoxW.List Let does not fire spurious Click", f.LstClicks, lngBefore

    ' Toggle Sorted = True across ReCreateListBox
    f.ListBoxW1.RemoveItem 3 ' remove empty before sort comparison
    lngBefore = f.LstClicks
    f.ListBoxW1.Sorted = True
    AssertEqualLong "ListBoxW ReCreate Sorted preserves ListCount", f.ListBoxW1.ListCount, 3&
    AssertEqualStr "ListBoxW ReCreate Sorted item 0 = Beta", f.ListBoxW1.List(0), "Beta"
    AssertEqualLong "ListBoxW ReCreate Sorted preserves ItemData(0) = 10", f.ListBoxW1.ItemData(0), 10&
    AssertEqualLong "ListBoxW ReCreate Sorted updates ListIndex = 0", f.ListBoxW1.ListIndex, 0&
    AssertEqualLong "ListBoxW ReCreate Sorted no spurious Click", f.LstClicks, lngBefore
    f.ListBoxW1.Sorted = False

    ' Empty MultiSelect ReCreateListBox must not raise Err 380
    f.ListBoxW1.Clear
    f.ListBoxW1.MultiSelect = vbMultiSelectSimple
    f.ListBoxW1.MultiSelect = vbMultiSelectNone
    AssertEqualLong "ListBoxW Clear resets InsertMark = -1", f.ListBoxW1.InsertMark, -1&
    f.ListBoxW1.AddItem "Wide Item For Extent"
    AssertTrue "ListBoxW.GetIdealHorizontalExtent >= 0", (f.ListBoxW1.GetIdealHorizontalExtent >= 0)
    f.ListBoxW1.MultiSelect = vbMultiSelectSimple
    f.ListBoxW1.ListIndex = 0
    f.ListBoxW1.ListIndex = -1
    AssertEqualLong "ListBoxW MultiSelect ListIndex = -1 valid no-op", f.ListBoxW1.ListIndex, 0&
    f.ListBoxW1.MultiSelect = vbMultiSelectNone

    ' Checkbox style & state preservation across Sorted recreate + ItemBeforeCheck cancel + RemoveItem
    f.ListBoxWCheck.AddItem "Zeta"
    f.ListBoxWCheck.AddItem "Alpha"
    f.ListBoxWCheck.AddItem "Middle"
    f.ListBoxWCheck.ItemChecked(0) = True
    f.ListBoxWCheck.ItemChecked(2) = True
    AssertEqualLong "ListBoxWCheck CheckedIndices.Count = 2", f.ListBoxWCheck.CheckedIndices.Count, 2&
    f.LstCancelCheck = True
    f.ListBoxWCheck.ItemChecked(1) = True
    f.LstCancelCheck = False
    AssertTrue "ListBoxWCheck ItemBeforeCheck Cancel honored", (f.ListBoxWCheck.ItemChecked(1) = False)
    f.ListBoxWCheck.Sorted = True
    AssertEqualStr "ListBoxWCheck Sorted item 0 = Alpha", f.ListBoxWCheck.List(0), "Alpha"
    AssertTrue "ListBoxWCheck Sorted Alpha unchecked", (f.ListBoxWCheck.ItemChecked(0) = False)
    AssertTrue "ListBoxWCheck Sorted Middle checked", (f.ListBoxWCheck.ItemChecked(1) = True)
    AssertTrue "ListBoxWCheck Sorted Zeta checked", (f.ListBoxWCheck.ItemChecked(2) = True)
    f.ListBoxWCheck.RemoveItem 0
    AssertTrue "ListBoxWCheck RemoveItem shifts checked", (f.ListBoxWCheck.ItemChecked(0) = True And f.ListBoxWCheck.ItemChecked(1) = True)

    ' Option style & state preservation
    f.ListBoxWOpt.AddItem "Opt0"
    f.ListBoxWOpt.AddItem "Opt1"
    f.ListBoxWOpt.AddItem "Opt2"
    f.ListBoxWOpt.OptionIndex = 1
    AssertEqualLong "ListBoxWOpt OptionIndex = 1", f.ListBoxWOpt.OptionIndex, 1&
    f.ListBoxWOpt.RemoveItem 0
    AssertEqualLong "ListBoxWOpt RemoveItem before shifts OptionIndex = 0", f.ListBoxWOpt.OptionIndex, 0&
    f.ListBoxWOpt.InsertMark = -1
    AssertEqualLong "ListBoxW WM_DRAWITEM NULL lParam safe", SendMessageW(f.ListBoxW1.hWndUserControl, WM_DRAWITEM, 0&, 0&), 0&
    AssertEqualLong "ListBoxW WM_MEASUREITEM NULL lParam safe", SendMessageW(f.ListBoxW1.hWndUserControl, WM_MEASUREITEM, 0&, 0&), 0&

    ' Wave A4 ListBoxW regressions
    SetCursor LoadCursorW(0&, IDC_ARROW)
    f.ListBoxW1.MousePointer = vbCustom
    Set f.ListBoxW1.MouseIcon = New StdPicture
    SendMessageW f.ListBoxW1.hWnd, WM_SETCURSOR, f.ListBoxW1.hWnd, 1&
    AssertTrue "ListBoxW empty MouseIcon keeps non-zero cursor", (GetCursor() <> 0)
    f.ListBoxW1.MousePointer = vbDefault
    Set f.ListBoxW1.MouseIcon = Nothing

    For i = 1 To 20
        f.ListBoxW1.AddItem "Row" & CStr(i)
    Next i
    f.ListBoxW1.TopIndex = 5
    lngBefore = f.LstScrolls
    f.ListBoxW1.UseTabStops = False
    f.ListBoxW1.UseTabStops = True
    AssertEqualLong "ListBoxW ReCreate no spurious Scroll", f.LstScrolls, lngBefore
    AssertTrue "ListBoxW ReCreate preserves TopIndex >= 1", (f.ListBoxW1.TopIndex >= 1&)

    ' 2. ComboBoxW
    AssertTrue "ComboBoxW hWnd <> 0", (f.ComboBoxW1.hWnd <> 0)
    AssertTrue "ComboBoxW hWndEdit <> 0", (f.ComboBoxW1.hWndEdit <> 0)
    AssertTrue "ComboBoxW hWndList <> 0", (f.ComboBoxW1.hWndList <> 0)
    AssertEqualLong "ComboBoxW initial ListIndex = -1", f.ComboBoxW1.ListIndex, -1&
    f.ComboBoxW1.AddItem "Charlie"
    f.ComboBoxW1.ItemData(0) = 100
    f.ComboBoxW1.AddItem "Alpha"
    f.ComboBoxW1.ItemData(1) = 200
    f.ComboBoxW1.AddItem sUni
    f.ComboBoxW1.ItemData(2) = 300
    f.ComboBoxW1.AddItem vbNullString
    AssertEqualLong "ComboBoxW.ListCount = 4", f.ComboBoxW1.ListCount, 4&
    AssertEqualStr "ComboBoxW Unicode List(2)", f.ComboBoxW1.List(2), sUni
    AssertEqualStr "ComboBoxW empty List(3)", f.ComboBoxW1.List(3), vbNullString
    AssertEqualLong "ComboBoxW.FindItem empty string", f.ComboBoxW1.FindItem(vbNullString), 3&
    f.ComboBoxW1.RemoveItem 3

    AssertTrue "ComboBoxW MaxLength = 0 gives >255 limit", (SendMessageW(f.ComboBoxW1.hWndEdit, EM_GETLIMITTEXT, 0&, 0&) > 255&)
    f.ComboBoxW1.MaxLength = 8
    f.ComboBoxW1.Text = "1234567890"
    AssertEqualStr "ComboBoxW MaxLength = 8 truncates Text", f.ComboBoxW1.Text, "12345678"
    f.ComboBoxW1.MaxLength = 0
    f.ComboBoxW1.Text = vbNullString
    AssertEqualStr "ComboBoxW empty Text = ''", f.ComboBoxW1.Text, vbNullString
    f.ComboBoxW1.Text = "HelloWorld"
    f.ComboBoxW1.SelStart = 5
    f.ComboBoxW1.SelLength = 5
    AssertEqualStr "ComboBoxW.SelText = World", f.ComboBoxW1.SelText, "World"
    f.ComboBoxW1.SelText = vbNullString
    AssertEqualStr "ComboBoxW SelText replace with ''", f.ComboBoxW1.Text, "Hello"
    f.ComboBoxW1.CueBanner = "Type..."
    AssertEqualStr "ComboBoxW.CueBanner", f.ComboBoxW1.CueBanner, "Type..."
    f.ComboBoxW1.CueBanner = vbNullString
    AssertEqualLong "ComboBoxW.FindItem exact Alpha = 1", f.ComboBoxW1.FindItem("Alpha"), 1&
    AssertEqualLong "ComboBoxW.SelectItem 'Uni-' = 2", f.ComboBoxW1.SelectItem("Uni-"), 2&
    f.ComboBoxW1.Text = "KeepEditText"
    f.ComboBoxW1.Locked = True
    AssertTrue "ComboBoxW.Locked = True", f.ComboBoxW1.Locked
    f.ComboBoxW1.Locked = False
    f.ComboBoxW1.ExtendedUI = True
    AssertTrue "ComboBoxW.ExtendedUI = True", f.ComboBoxW1.ExtendedUI
    f.ComboBoxW1.MaxDropDownItems = 12
    AssertEqualLong "ComboBoxW.MaxDropDownItems = 12", CLng(f.ComboBoxW1.MaxDropDownItems), 12&
    On Error Resume Next
    Err.Clear
    f.ComboBoxW1.MaxDropDownItems = 0
    blnErr = (Err.Number = 380)
    On Error GoTo Wave5Err
    AssertTrue "ComboBoxW MaxDropDownItems = 0 raises 380", blnErr

    lngBefore = f.CboClicks
    lngBefore2 = f.CboChanges
    f.ComboBoxW1.Sorted = True
    AssertEqualStr "ComboBoxW ReCreate Sorted item 0 = Alpha", f.ComboBoxW1.List(0), "Alpha"
    AssertEqualLong "ComboBoxW ReCreate Sorted preserves ItemData(0) = 200", f.ComboBoxW1.ItemData(0), 200&
    AssertEqualStr "ComboBoxW ReCreate Sorted preserves Text", f.ComboBoxW1.Text, "KeepEditText"
    AssertEqualLong "ComboBoxW ReCreate Sorted no spurious Click", f.CboClicks, lngBefore
    AssertEqualLong "ComboBoxW ReCreate Sorted no spurious Change", f.CboChanges, lngBefore2
    AssertTrue "ComboBoxW.GetIdealHorizontalExtent >= 0", (f.ComboBoxW1.GetIdealHorizontalExtent >= 0)

    f.ComboBoxWList.AddItem "First"
    f.ComboBoxWList.AddItem "Second"
    f.ComboBoxWList.Text = "Second"
    AssertEqualLong "ComboBoxW DropDownList Text Let selects index 1", f.ComboBoxWList.ListIndex, 1&
    On Error Resume Next
    Err.Clear
    f.ComboBoxWList.Text = "NonExistent"
    blnErr = (Err.Number = 383)
    On Error GoTo Wave5Err
    AssertTrue "ComboBoxW DropDownList Text Let nonexistent raises 383", blnErr
    AssertEqualLong "ComboBoxW WM_DRAWITEM NULL lParam safe", SendMessageW(f.ComboBoxW1.hWndUserControl, WM_DRAWITEM, 0&, 0&), 0&
    AssertEqualLong "ComboBoxW WM_MEASUREITEM NULL lParam safe", SendMessageW(f.ComboBoxW1.hWndUserControl, WM_MEASUREITEM, 0&, 0&), 0&

    ' Wave A4 ComboBoxW regressions
    f.ComboBoxW1.ListIndex = -1
    f.ComboBoxW1.Text = "UnsavedEdit"
    f.ComboBoxW1.List(0) = "AlphaUpdated"
    AssertEqualStr "ComboBoxW List Let with ListIndex=-1 preserves Text", f.ComboBoxW1.Text, "UnsavedEdit"
    AssertEqualStr "ComboBoxW List Let updates List(0)", f.ComboBoxW1.List(0), "AlphaUpdated"

    f.ComboBoxWList.AddItem vbNullString
    f.ComboBoxWList.Text = vbNullString
    AssertEqualLong "ComboBoxW DropDownList Text = '' selects empty item", f.ComboBoxWList.ListIndex, 2&
    AssertEqualStr "ComboBoxW DropDownList Text = '' reads ''", f.ComboBoxWList.Text, vbNullString

    For i = 1 To 25
        f.ComboBoxW1.AddItem "Item" & CStr(i)
    Next i
    f.ComboBoxW1.TopIndex = 5
    lngBefore = f.CboScrolls
    f.ComboBoxW1.Sorted = False
    AssertEqualLong "ComboBoxW ReCreate no spurious Scroll", f.CboScrolls, lngBefore

    SetCursor LoadCursorW(0&, IDC_ARROW)
    f.ComboBoxW1.MousePointer = vbCustom
    Set f.ComboBoxW1.MouseIcon = New StdPicture
    SendMessageW f.ComboBoxW1.hWnd, WM_SETCURSOR, f.ComboBoxW1.hWnd, 1&
    AssertTrue "ComboBoxW empty MouseIcon keeps non-zero cursor", (GetCursor() <> 0)
    f.ComboBoxW1.MousePointer = vbDefault
    Set f.ComboBoxW1.MouseIcon = Nothing

    ' 3. VirtualCombo
    AssertTrue "VirtualCombo hWnd <> 0", (f.VirtualCombo1.hWnd <> 0)
    AssertTrue "VirtualCombo hWndEdit <> 0", (f.VirtualCombo1.hWndEdit <> 0)
    AssertTrue "VirtualCombo hWndList <> 0", (f.VirtualCombo1.hWndList <> 0)
    AssertTrue "VirtualCombo MaxLength = 0 gives >255 limit", (SendMessageW(f.VirtualCombo1.hWndEdit, EM_GETLIMITTEXT, 0&, 0&) > 255&)
    f.VirtualCombo1.ListCount = 25
    AssertEqualLong "VirtualCombo.ListCount = 25", f.VirtualCombo1.ListCount, 25&
    AssertEqualStr "VirtualCombo.List(0)", f.VirtualCombo1.List(0), "VItem 0"
    AssertEqualStr "VirtualCombo.List(5) empty", f.VirtualCombo1.List(5), vbNullString
    AssertEqualStr "VirtualCombo.List(10) Unicode", f.VirtualCombo1.List(10), "Uni-" & ChrW$(&H3B1) & "-10"

    ' Verify LB_GETTEXT NUL-termination in non-empty and empty cases
    strBuf = String$(32, "X")
    lngRet = SendMessageW(f.VirtualCombo1.hWndList, LB_GETTEXT, 0&, StrPtr(strBuf))
    AssertEqualLong "VirtualCombo LB_GETTEXT(0) len = 7", lngRet, 7&
    AssertEqualLong "VirtualCombo LB_GETTEXT(0) NUL-terminated", lstrlenW(StrPtr(strBuf)), 7&
    strBuf = String$(32, "X")
    lngRet = SendMessageW(f.VirtualCombo1.hWndList, LB_GETTEXT, 5&, StrPtr(strBuf))
    AssertEqualLong "VirtualCombo LB_GETTEXT(5) len = 0", lngRet, 0&
    AssertEqualLong "VirtualCombo LB_GETTEXT(5) NUL-terminated", lstrlenW(StrPtr(strBuf)), 0&

    AssertEqualLong "VirtualCombo.FindItem exact", f.VirtualCombo1.FindItem("VItem 12", -1, False), 12&
    AssertEqualLong "VirtualCombo.FindItem partial", f.VirtualCombo1.FindItem("VItem 1", 10, True), 11&
    AssertEqualLong "VirtualCombo.SelectItem partial 'Uni-'", f.VirtualCombo1.SelectItem("Uni-"), 10&
    AssertEqualStr "VirtualCombo.SelectItem sets full matched item text", f.VirtualCombo1.Text, "Uni-" & ChrW$(&H3B1) & "-10"

    lngBefore = f.VcbClicks
    lngBefore2 = f.VcbChanges
    f.VirtualCombo1.IntegralHeight = False
    AssertEqualLong "VirtualCombo ReCreate preserves ListCount = 25", f.VirtualCombo1.ListCount, 25&
    AssertEqualLong "VirtualCombo ReCreate preserves ListIndex = 10", f.VirtualCombo1.ListIndex, 10&
    AssertEqualStr "VirtualCombo ReCreate preserves Text", f.VirtualCombo1.Text, "Uni-" & ChrW$(&H3B1) & "-10"
    AssertEqualLong "VirtualCombo ReCreate no spurious Click", f.VcbClicks, lngBefore
    AssertEqualLong "VirtualCombo ReCreate no spurious Change", f.VcbChanges, lngBefore2
    AssertTrue "VirtualCombo.GetIdealHorizontalExtent >= 0", (f.VirtualCombo1.GetIdealHorizontalExtent >= 0)
    AssertEqualLong "VirtualCombo WM_DRAWITEM NULL lParam safe", SendMessageW(f.VirtualCombo1.hWndUserControl, WM_DRAWITEM, 0&, 0&), 0&

    ' 4. FontCombo
    AssertTrue "FontCombo1 hWnd <> 0", (f.FontCombo1.hWnd <> 0)
    AssertTrue "FontCombo1 hWndEdit <> 0", (f.FontCombo1.hWndEdit <> 0)
    AssertTrue "FontCombo1 hWndList <> 0", (f.FontCombo1.hWndList <> 0)
    AssertTrue "FontCombo1.ListCount > 0", (f.FontCombo1.ListCount > 0)
    lngOrigCount = f.FontCombo1.ListCount

    ' Verify no duplicate font names in list
    blnDup = False
    For i = 0 To lngOrigCount - 2
        sTmp = f.FontCombo1.List(i)
        If StrComp(sTmp, f.FontCombo1.List(i + 1), vbTextCompare) = 0 Then
            blnDup = True
            Exit For
        End If
    Next i
    AssertTrue "FontCombo1 no consecutive duplicate font entries", (blnDup = False)

    If lngOrigCount >= 2 Then
        sFontA = f.FontCombo1.List(0)
        sFontB = f.FontCombo1.List(lngOrigCount - 1)
    Else
        sFontA = f.FontCombo1.List(0)
        sFontB = sFontA
    End If

    ' RestoreRecent preserves real fonts and deduplicates + filters nonexistent
    f.FontCombo1.RestoreRecent Array("NoSuchFont_XYZ_999", sFontA, sFontA, sFontB, "FakeFont_ABC")
    AssertEqualLong "FontCombo1 RestoreRecent filtered & deduplicated RecentCount = 2", f.FontCombo1.RecentCount, 2&
    AssertEqualLong "FontCombo1 RestoreRecent ListCount = Orig + 2", f.FontCombo1.ListCount, lngOrigCount + 2&
    AssertEqualStr "FontCombo1 recent(0) = FontA", f.FontCombo1.List(0), sFontA
    AssertEqualStr "FontCombo1 recent(1) = FontB", f.FontCombo1.List(1), sFontB
    vSaved = f.FontCombo1.SaveRecent
    AssertTrue "FontCombo1 SaveRecent returns 2-item array", (IsArray(vSaved) And (UBound(vSaved) - LBound(vSaved) + 1) = 2)
    f.FontCombo1.ClearRecent
    AssertEqualLong "FontCombo1 ClearRecent resets RecentCount = 0", f.FontCombo1.RecentCount, 0&
    AssertEqualLong "FontCombo1 ClearRecent restores original ListCount", f.FontCombo1.ListCount, lngOrigCount

    ' Test BuddyControl binding & font size population
    f.FontCombo1.BuddyControl = f.FontCombo2
    AssertTrue "FontCombo1.BuddyControl Is FontCombo2", (f.FontCombo1.BuddyControl Is f.FontCombo2)
    lngIdx = f.FontCombo1.FindItem("Arial")
    If lngIdx < 0 Then lngIdx = 0
    f.FontCombo1.ListIndex = lngIdx
    AssertTrue "FontCombo2 buddy populated with font sizes", (f.FontCombo2.ListCount > 0)
    f.FontCombo1.BuddyControl = Nothing
    AssertTrue "FontCombo1.BuddyControl detached Is Nothing", (f.FontCombo1.BuddyControl Is Nothing)
    AssertEqualLong "FontCombo2 restored font list after detach", f.FontCombo2.ListCount, lngOrigCount

    f.FontCombo1.FontPitch = FtcFontPitchFixed
    AssertEqualLong "FontCombo1.FontPitch = FtcFontPitchFixed", f.FontCombo1.FontPitch, FtcFontPitchFixed
    f.FontCombo1.FontPitch = FtcFontPitchAll
    AssertTrue "FontCombo1.GetIdealHorizontalExtent >= 0", (f.FontCombo1.GetIdealHorizontalExtent >= 0)
    AssertEqualLong "FontCombo1 WM_DRAWITEM NULL lParam safe", SendMessageW(f.FontCombo1.hWndUserControl, WM_DRAWITEM, 0&, 0&), 0&

    Unload f
    Set f = Nothing
    DoEvents
    AssertTrue "Wave 5 form unloaded cleanly", True
    Exit Sub

Wave5Err:
    RecordSuiteError "TestSuite_Wave5", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
