Attribute VB_Name = "modTestsWave6"
Option Explicit

Private Type RECT_W6
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function LoadIconW Lib "user32" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Private Declare Function CopyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long

Private Const WM_NOTIFY As Long = &H4E
Private Const WM_DRAWITEM As Long = &H2B
Private Const WM_STYLECHANGED As Long = &H7D
Private Const GWL_STYLE As Long = (-16)
Private Const CB_GETCOUNT As Long = &H146
Private Const WM_USER As Long = &H400
Private Const CBEM_GETEXTENDEDSTYLE As Long = (WM_USER + 9)
Private Const CBES_EX_NOEDITIMAGEINDENT As Long = &H2
Private Const CBES_EX_TEXTENDELLIPSIS As Long = &H20
Private Const TCM_FIRST As Long = &H1300
Private Const TCM_GETITEMCOUNT As Long = (TCM_FIRST + 4)
Private Const TCM_GETITEMRECT As Long = (TCM_FIRST + 10)
Private Const IDI_APPLICATION As Long = 32512&
Private Const IDI_ASTERISK As Long = 32516&

Public Sub TestSuite_Wave6()
    On Error GoTo Wave6Err
    Dim f As frmWave6
    Dim hIcon1 As Long, hIcon2 As Long
    Dim oPic1 As IPictureDisp, oPic2 As IPictureDisp
    Dim itm1 As ImcComboItem, itm2 As ImcComboItem, itmFound As ImcComboItem
    Dim tab1 As TbsTab, tab2 As TbsTab, tabHit As TbsTab
    Dim objTag As clsTestCollection
    Dim hr As TbsHitResultConstants
    Dim rcTab As RECT_W6
    Dim sUni As String
    Dim lngErr As Long, lngClicks As Long, lngExtStyle As Long, lngSelBefore As Long

    LogLine vbNullString
    LogLine "--- Suite 10: Wave 6 Controls (ImageCombo, TabStrip) ---"

    Set f = New frmWave6
    Load f
    f.Show
    DoEvents

    sUni = "Uni-" & ChrW$(&H3B1) & ChrW$(&H3B2)

    ' Build ImageList fixture with 2 icons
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
    AssertTrue "Wave 6 icon fixtures created", (Not oPic1 Is Nothing And Not oPic2 Is Nothing)
    f.ImageList1.ListImages.Add , "ico1", oPic1
    f.ImageList1.ListImages.Add , "ico2", oPic2

    ' 1. ImageCombo (DropDownCombo, SimpleCombo, DropDownList)
    AssertTrue "ImageCombo1.hWnd <> 0", (f.ImageCombo1.hWnd <> 0)
    AssertTrue "ImageCombo1.hWndCombo <> 0", (f.ImageCombo1.hWndCombo <> 0)
    AssertTrue "ImageCombo1.hWndEdit <> 0", (f.ImageCombo1.hWndEdit <> 0)
    AssertTrue "ImageCombo1.hWndList <> 0", (f.ImageCombo1.hWndList <> 0)
    AssertTrue "ImageCombo1.hWndUserControl <> 0", (f.ImageCombo1.hWndUserControl <> 0)
    AssertTrue "ImageComboSimple.hWnd <> 0", (f.ImageComboSimple.hWnd <> 0)
    AssertTrue "ImageComboSimple.hWndEdit <> 0", (f.ImageComboSimple.hWndEdit <> 0)
    AssertTrue "ImageComboList.hWnd <> 0", (f.ImageComboList.hWnd <> 0)
    AssertEqualLong "ImageComboList.hWndEdit = 0", f.ImageComboList.hWndEdit, 0&

    Set f.ImageCombo1.ImageList = f.ImageList1
    AssertTrue "ImageCombo1 ImageList bound", (f.ImageCombo1.ImageList Is f.ImageList1)
    AssertTrue "ImageCombo1 GetItemHeight > 0", (f.ImageCombo1.GetItemHeight > 0)
    f.ImageCombo1.ImageList = vbNullString
    AssertTrue "ImageCombo1 ImageList detached", (f.ImageCombo1.ImageList Is Nothing)
    Set f.ImageCombo1.ImageList = f.ImageList1

    Set itm1 = f.ImageCombo1.ComboItems.Add(, "k1", "Alpha", "ico1", "ico2", 1)
    Set itm2 = f.ImageCombo1.ComboItems.Add(, "k2", sUni, 2, "ico1", 0)
    f.ImageCombo1.ComboItems.Add , "kEmpty", vbNullString, "ico1"
    AssertEqualLong "ImageCombo1 ComboItems.Count = 3", f.ImageCombo1.ComboItems.Count, 3&
    AssertEqualLong "ImageCombo1 CB_GETCOUNT = 3", SendMessageW(f.ImageCombo1.hWnd, CB_GETCOUNT, 0&, 0&), 3&
    AssertEqualStr "ImageCombo1 Unicode Item(2).Text", itm2.Text, sUni
    AssertEqualStr "ImageCombo1 Item(3) empty Text", f.ImageCombo1.ComboItems(3).Text, vbNullString
    AssertEqualLong "ImageCombo1 Item(1).Indentation = 1", itm1.Indentation, 1&
    AssertEqualStr "ImageCombo1 Item(1).SelImage Variant key", CStr(itm1.SelImage), "ico2"
    AssertEqualLong "ImageCombo1 Item(1).SelImageIndex = 2", itm1.SelImageIndex, 2&

    itm1.SelImage = "ico1"
    AssertEqualStr "ImageCombo1 SelImage Let String key", CStr(itm1.SelImage), "ico1"
    AssertEqualLong "ImageCombo1 SelImageIndex updated = 1", itm1.SelImageIndex, 1&
    itm1.SelImage = "ico2"

    ' Negative Indentation must raise Err 380 before inserting into collection/native control
    On Error Resume Next
    Err.Clear
    f.ImageCombo1.ComboItems.Add , "kBad", "Bad", , , -1
    lngErr = Err.Number
    On Error GoTo Wave6Err
    AssertEqualLong "ImageCombo1 Add Indentation=-1 raises Err 380", lngErr, 380&
    AssertEqualLong "ImageCombo1 Count stays 3 (no desync)", f.ImageCombo1.ComboItems.Count, 3&
    AssertEqualLong "ImageCombo1 CB_GETCOUNT stays 3 (no desync)", SendMessageW(f.ImageCombo1.hWnd, CB_GETCOUNT, 0&, 0&), 3&

    On Error Resume Next
    Err.Clear
    itm1.Indentation = -1
    lngErr = Err.Number
    On Error GoTo Wave6Err
    AssertEqualLong "ImageCombo1 Item.Indentation=-1 raises Err 380", lngErr, 380&

    ' ImcComboItem.Key rename / same / case / duplicate / clear
    itm1.Key = "k1"
    AssertEqualStr "ImageCombo1 Item.Key same key", itm1.Key, "k1"
    itm1.Key = "K1"
    AssertEqualStr "ImageCombo1 Item.Key case change", itm1.Key, "K1"
    itm1.Key = "k1b"
    AssertEqualStr "ImageCombo1 Item.Key rename", f.ImageCombo1.ComboItems("k1b").Text, "Alpha"
    On Error Resume Next
    Err.Clear
    itm1.Key = "k2"
    lngErr = Err.Number
    On Error GoTo Wave6Err
    AssertEqualLong "ImageCombo1 Item.Key duplicate raises Err 457", lngErr, 457&
    AssertEqualStr "ImageCombo1 Item.Key unchanged on dup err", itm1.Key, "k1b"
    itm1.Key = vbNullString
    AssertEqualStr "ImageCombo1 Item.Key clear", itm1.Key, vbNullString
    itm1.Key = "k1"

    ' Selected = False on unselected item must NOT fire spurious Click
    lngClicks = f.ImcClickCount
    itm1.Selected = False
    AssertEqualLong "ImageCombo1 unselected.Selected=False no Click", f.ImcClickCount, lngClicks
    itm2.Selected = True
    AssertEqualLong "ImageCombo1 Item(2).Selected=True fires Click", f.ImcClickCount, lngClicks + 1
    AssertEqualLong "ImageCombo1 SelectedItem.Index = 2", f.ImageCombo1.SelectedItem.Index, 2&

    ' ShowImages toggle preserves CBES_EX_TEXTENDELLIPSIS
    f.ImageCombo1.ShowImages = False
    f.ImageCombo1.EllipsisFormat = ImcEllipsisFormatEnd
    f.ImageCombo1.ShowImages = True
    lngExtStyle = SendMessageW(f.ImageCombo1.hWnd, CBEM_GETEXTENDEDSTYLE, 0&, 0&)
    AssertEqualLong "ImageCombo1 ShowImages=True clears NOEDITIMAGEINDENT", (lngExtStyle And CBES_EX_NOEDITIMAGEINDENT), 0&
    If ComCtlsSupportLevel() >= 2 Then
        AssertEqualLong "ImageCombo1 ShowImages=True preserves TEXTENDELLIPSIS", (lngExtStyle And CBES_EX_TEXTENDELLIPSIS), CBES_EX_TEXTENDELLIPSIS
    End If

    ' FindItem (exact, partial, wrap, empty string)
    Set itmFound = f.ImageCombo1.FindItem("alpha")
    AssertTrue "ImageCombo1 FindItem exact", (Not itmFound Is Nothing And itmFound.Index = 1&)
    Set itmFound = f.ImageCombo1.FindItem("Uni", 3, True, True)
    AssertTrue "ImageCombo1 FindItem partial+wrap", (Not itmFound Is Nothing And itmFound.Index = 2&)
    Set itmFound = f.ImageCombo1.FindItem(vbNullString)
    AssertTrue "ImageCombo1 FindItem empty string", (Not itmFound Is Nothing And itmFound.Index = 3&)

    ' Text / SelStart / SelLength / SelText
    f.ImageCombo1.Text = "HelloWorld"
    f.ImageCombo1.SelStart = 5
    f.ImageCombo1.SelLength = 5
    AssertEqualStr "ImageCombo1 SelText read", f.ImageCombo1.SelText, "World"
    f.ImageCombo1.SelText = "VB6"
    AssertEqualStr "ImageCombo1 Text after SelText replace", f.ImageCombo1.Text, "HelloVB6"
    f.ImageComboSimple.ComboItems.Add , , sUni
    f.ImageComboSimple.Text = sUni
    AssertEqualStr "ImageComboSimple Unicode Text", f.ImageComboSimple.Text, sUni
    f.ImageComboSimple.Text = vbNullString
    AssertEqualStr "ImageComboSimple empty Text", f.ImageComboSimple.Text, vbNullString

    ' Null WM_NOTIFY safety and Item Remove/Clear Index=0 cleanup
    AssertEqualLong "ImageCombo1 WM_NOTIFY(lParam=0) safe", SendMessageW(f.ImageCombo1.hWndUserControl, WM_NOTIFY, 0&, 0&), 0&
    f.ImageCombo1.ComboItems.Remove 1
    AssertEqualLong "ImageCombo1 removed item Index = 0", itm1.Index, 0&
    f.ImageCombo1.ComboItems.Clear
    AssertEqualLong "ImageCombo1 cleared item Index = 0", itm2.Index, 0&
    AssertEqualLong "ImageCombo1 ComboItems.Count = 0", f.ImageCombo1.ComboItems.Count, 0&

    ' 2. TabStrip (Tabs & Buttons styles)
    AssertTrue "TabStrip1.hWnd <> 0", (f.TabStrip1.hWnd <> 0)
    AssertTrue "TabStrip1.hWndUserControl <> 0", (f.TabStrip1.hWndUserControl <> 0)
    AssertTrue "TabStripBtn.hWnd <> 0", (f.TabStripBtn.hWnd <> 0)
    Set f.TabStrip1.ImageList = f.ImageList1
    Set f.TabStripBtn.ImageList = f.ImageList1
    AssertTrue "TabStrip1 ImageList bound", (f.TabStrip1.ImageList Is f.ImageList1)

    Set tab1 = f.TabStrip1.Tabs.Add(, "t1", "Tab &One", "ico1")
    Set tab2 = f.TabStrip1.Tabs.Add(, "t2", sUni, "ico2")
    f.TabStrip1.Tabs.Add , "t3", "Tab Three"
    AssertEqualLong "TabStrip1 Tabs.Count = 3", f.TabStrip1.Tabs.Count, 3&
    AssertEqualLong "TabStrip1 TCM_GETITEMCOUNT = 3", SendMessageW(f.TabStrip1.hWnd, TCM_GETITEMCOUNT, 0&, 0&), 3&
    AssertEqualStr "TabStrip1 Unicode Tab(2).Caption", tab2.Caption, sUni

    ' Duplicate key Err 457 without native desync
    On Error Resume Next
    Err.Clear
    f.TabStrip1.Tabs.Add , "t1", "Dup"
    lngErr = Err.Number
    On Error GoTo Wave6Err
    AssertEqualLong "TabStrip1 Add dup key raises Err 457", lngErr, 457&
    AssertEqualLong "TabStrip1 Count stays 3 after dup err", f.TabStrip1.Tabs.Count, 3&
    AssertEqualLong "TabStrip1 TCM_GETITEMCOUNT stays 3 after dup err", SendMessageW(f.TabStrip1.hWnd, TCM_GETITEMCOUNT, 0&, 0&), 3&

    ' Tab.Key rename / same / case / duplicate / clear
    tab1.Key = "t1"
    AssertEqualStr "TabStrip1 Tab.Key same key", tab1.Key, "t1"
    tab1.Key = "T1"
    AssertEqualStr "TabStrip1 Tab.Key case change", tab1.Key, "T1"
    tab1.Key = "t1b"
    AssertEqualStr "TabStrip1 Tab.Key rename", f.TabStrip1.Tabs("t1b").Caption, "Tab &One"
    On Error Resume Next
    Err.Clear
    tab1.Key = "t2"
    lngErr = Err.Number
    On Error GoTo Wave6Err
    AssertEqualLong "TabStrip1 Tab.Key dup raises Err 457", lngErr, 457&
    AssertEqualStr "TabStrip1 Tab.Key unchanged on dup err", tab1.Key, "t1b"
    tab1.Key = vbNullString
    AssertEqualStr "TabStrip1 Tab.Key clear", tab1.Key, vbNullString
    tab1.Key = "t1"

    ' TabBeforeClick cancel vs TabClick
    tab1.Selected = True
    lngClicks = f.TbsClickCount
    f.TbsCancelNext = True
    tab2.Selected = True
    AssertEqualLong "TabStrip1 TabBeforeClick Cancel=True keeps selection=1", f.TabStrip1.SelectedItem.Index, 1&
    AssertEqualLong "TabStrip1 TabBeforeClick Cancel=True suppresses TabClick", f.TbsClickCount, lngClicks
    f.TbsCancelNext = False
    tab2.Selected = True
    AssertEqualLong "TabStrip1 Tab(2).Selected=True selects Tab 2", f.TabStrip1.SelectedItem.Index, 2&
    AssertEqualLong "TabStrip1 TabClick fired", f.TbsClickCount, lngClicks + 1
    AssertEqualStr "TabStrip1 TabClick last key = t2", f.TbsLastTabKey, "t2"

    ' TabStripBtn Pressed / HighLighted / Object Tag / ToolTip / ReCreateTabStrip
    Set objTag = New clsTestCollection
    f.TabStripBtn.Tabs.Add , "b1", "Btn1", "ico1"
    f.TabStripBtn.Tabs.Add , "b2", "Btn2", "ico2"
    With f.TabStripBtn.Tabs(1)
        Set .Tag = objTag
        .HighLighted = True
        .ToolTipText = String$(100, "T")
    End With
    f.TabStripBtn.Tabs(2).ToolTipText = "ShortTip"
    f.TabStripBtn.Tabs(2).Selected = True
    f.TabStripBtn.Tabs(1).Pressed = True
    AssertTrue "TabStripBtn Pressed=True before recreate", f.TabStripBtn.Tabs(1).Pressed
    AssertTrue "TabStripBtn HighLighted=True before recreate", f.TabStripBtn.Tabs(1).HighLighted
    AssertTrue "TabStripBtn Object Tag before recreate", (f.TabStripBtn.Tabs(1).Tag Is objTag)

    If Not f.TabStripBtn.SelectedItem Is Nothing Then lngSelBefore = f.TabStripBtn.SelectedItem.Index Else lngSelBefore = 0&
    f.TabStripBtn.HotTracking = Not f.TabStripBtn.HotTracking
    AssertEqualLong "TabStripBtn ReCreate preserves Tabs.Count", f.TabStripBtn.Tabs.Count, 2&
    AssertTrue "TabStripBtn ReCreate preserves ImageList", (f.TabStripBtn.ImageList Is f.ImageList1)
    If lngSelBefore > 0 Then
        AssertTrue "TabStripBtn ReCreate preserves SelectedItem not Nothing", (Not f.TabStripBtn.SelectedItem Is Nothing)
        If Not f.TabStripBtn.SelectedItem Is Nothing Then AssertEqualLong "TabStripBtn ReCreate preserves SelectedItem.Index", f.TabStripBtn.SelectedItem.Index, lngSelBefore
    Else
        AssertTrue "TabStripBtn ReCreate preserves SelectedItem Nothing", (f.TabStripBtn.SelectedItem Is Nothing)
    End If
    AssertTrue "TabStripBtn ReCreate preserves Object Tag", (f.TabStripBtn.Tabs(1).Tag Is objTag)
    AssertTrue "TabStripBtn ReCreate preserves Pressed", f.TabStripBtn.Tabs(1).Pressed
    AssertTrue "TabStripBtn ReCreate preserves HighLighted", f.TabStripBtn.Tabs(1).HighLighted
    AssertEqualStr "TabStripBtn ReCreate preserves Long ToolTipText", f.TabStripBtn.Tabs(1).ToolTipText, String$(100, "T")

    f.TabStrip1.HotTracking = Not f.TabStrip1.HotTracking
    AssertEqualLong "TabStrip1 ReCreate preserves Tabs.Count", f.TabStrip1.Tabs.Count, 3&
    AssertTrue "TabStrip1 ReCreate preserves SelectedItem not Nothing", (Not f.TabStrip1.SelectedItem Is Nothing)
    If Not f.TabStrip1.SelectedItem Is Nothing Then AssertEqualLong "TabStrip1 ReCreate preserves SelectedItem.Index", f.TabStrip1.SelectedItem.Index, 2&

    f.TabStripBtn.DeselectAll
    AssertTrue "TabStripBtn DeselectAll clears SelectedItem", (f.TabStripBtn.SelectedItem Is Nothing)

    ' HitTest + Client* + RowCount + BackColor + NULL message safety
    AssertTrue "TabStrip1 RowCount >= 1", (f.TabStrip1.RowCount >= 1&)
    AssertTrue "TabStrip1 ClientWidth > 0", (f.TabStrip1.ClientWidth > 0)
    AssertTrue "TabStrip1 ClientHeight > 0", (f.TabStrip1.ClientHeight > 0)
    If SendMessageW(f.TabStrip1.hWnd, TCM_GETITEMRECT, 0&, VarPtr(rcTab)) <> 0 Then
        hr = TbsHitResultNoWhere
        Set tabHit = f.TabStrip1.HitTest((rcTab.Left + 5) * Screen.TwipsPerPixelX, (rcTab.Top + 5) * Screen.TwipsPerPixelY, hr)
        AssertTrue "TabStrip1 HitTest hits Tab 1", (Not tabHit Is Nothing And tabHit.Index = 1&)
        AssertTrue "TabStrip1 HitTest HitResult <> NoWhere", (hr <> TbsHitResultNoWhere)
    End If
    hr = TbsHitResultItem
    Set tabHit = f.TabStrip1.HitTest(90000!, 90000!, hr)
    AssertTrue "TabStrip1 HitTest miss returns Nothing", (tabHit Is Nothing)
    AssertEqualLong "TabStrip1 HitTest miss resets HitResult=NoWhere", hr, TbsHitResultNoWhere

    f.TabStrip1.BackColor = vbCyan
    f.TabStrip1.DoubleBuffer = True
    f.TabStrip1.Refresh
    AssertEqualLong "TabStrip1 WM_NOTIFY(lParam=0) safe", SendMessageW(f.TabStrip1.hWndUserControl, WM_NOTIFY, 0&, 0&), 0&
    AssertEqualLong "TabStrip1 WM_DRAWITEM(lParam=0) safe", SendMessageW(f.TabStrip1.hWndUserControl, WM_DRAWITEM, 0&, 0&), 0&
    AssertEqualLong "TabStrip1 WM_STYLECHANGED(lParam=0) safe", SendMessageW(f.TabStrip1.hWnd, WM_STYLECHANGED, GWL_STYLE, 0&), 0&

    ' Remove/Clear Index=0 cleanup
    f.TabStrip1.Tabs.Remove 1
    AssertEqualLong "TabStrip1 removed tab Index = 0", tab1.Index, 0&
    f.TabStrip1.Tabs.Clear
    AssertEqualLong "TabStrip1 cleared tab Index = 0", tab2.Index, 0&
    AssertEqualLong "TabStrip1 Tabs.Count = 0", f.TabStrip1.Tabs.Count, 0&

    Unload f
    Set f = Nothing
    AssertTrue "Wave 6 form Unload clean", True
    Exit Sub
Wave6Err:
    RecordSuiteError "TestSuite_Wave6", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
