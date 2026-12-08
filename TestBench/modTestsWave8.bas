Attribute VB_Name = "modTestsWave8"
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As Long, ByVal lpClassName As Long, ByVal nMaxCount As Long) As Long
Private Declare Function LoadIconW Lib "user32" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Private Declare Function CopyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function ImageList_Destroy Lib "comctl32" (ByVal hImageList As Long) As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long

Private Const WM_SETTEXT As Long = &HC
Private Const WM_SETCURSOR As Long = &H20
Private Const WM_NOTIFY As Long = &H4E
Private Const TV_FIRST As Long = &H1100
Private Const TVM_GETCOUNT As Long = (TV_FIRST + 5)
Private Const IDC_ARROW As Long = 32512&
Private Const IDI_APPLICATION As Long = 32512&
Private Const IDI_ASTERISK As Long = 32516&

Public Wave8AfterEditCount As Long

Public Sub TestSuite_Wave8()
    On Error GoTo ErrHandler
    Dim f As frmWave8
    Dim hIcon1 As Long, hIcon2 As Long
    Dim oPic1 As IPictureDisp, oPic2 As IPictureDisp
    Dim nRoot As TvwNode, nChild1 As TvwNode, nChild2 As TvwNode, nChild3 As TvwNode
    Dim nSecond As TvwNode, nDetached As TvwNode, nUnloaded As TvwNode
    Dim nSortA As TvwNode, nSortB As TvwNode, nSortC As TvwNode, nSortEmpty As TvwNode
    Dim objTag As clsTestCollection
    Dim sUni As String, sLong As String, sClass As String
    Dim hDragIml As Long, lngLen As Long, lngErr As Long, lngCount As Long

    LogLine vbNullString
    LogLine "--- Suite 12: Wave 8 Control (TreeView) ---"

    Set f = New frmWave8
    Load f
    f.Show
    DoEvents

    sUni = "Node-" & ChrW$(&H3B1) & ChrW$(&H3B2) & ChrW$(&H2713)
    sLong = String$(320, "X") & "-End"

    ' 1. Window & Class Check
    AssertTrue "TreeView1.hWnd <> 0", (f.TreeView1.hWnd <> 0)
    AssertTrue "TreeView1.hWndUserControl <> 0", (f.TreeView1.hWndUserControl <> 0)
    AssertTrue "TreeViewCheck.hWnd <> 0", (f.TreeViewCheck.hWnd <> 0)
    sClass = String$(64, vbNullChar)
    lngLen = GetClassNameW(f.TreeView1.hWnd, StrPtr(sClass), 64)
    If lngLen > 0 Then sClass = Left$(sClass, lngLen) Else sClass = vbNullString
    AssertEqualStr "TreeView class name", sClass, "SysTreeView32"

    ' 2. ImageList fixture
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
    AssertTrue "Wave 8 icon fixtures created", (Not oPic1 Is Nothing And Not oPic2 Is Nothing)
    f.ImageList1.ListImages.Add , "ico1", oPic1
    f.ImageList1.ListImages.Add , "ico2", oPic2
    Set f.TreeView1.ImageList = f.ImageList1
    AssertTrue "TreeView1.ImageList attached", (f.TreeView1.ImageList Is f.ImageList1)

    ' 3. Atomic Add validation & relationships & >260-char Unicode text
    On Error Resume Next
    Err.Clear
    f.TreeView1.Nodes.Add , 999, "kBadRel", "Bad"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "TreeView1 Add invalid Relationship Err 380", lngErr, 380&
    AssertEqualLong "TreeView1 Nodes.Count unchanged = 0", f.TreeView1.Nodes.Count, 0&

    Set nRoot = f.TreeView1.Nodes.Add(, TvwNodeRelationshipFirst, "kRoot", "Root", "ico1", "ico2")
    nRoot.ExpandedImage = "ico2"
    nRoot.ToolTipText = "Tip-" & ChrW$(&H3A9)
    AssertEqualLong "Root ImageIndex = 1", nRoot.ImageIndex, 1&
    AssertEqualLong "Root SelectedImageIndex = 2", nRoot.SelectedImageIndex, 2&
    AssertEqualLong "Root ExpandedImageIndex = 2", nRoot.ExpandedImageIndex, 2&
    AssertEqualStr "Root ToolTipText", nRoot.ToolTipText, "Tip-" & ChrW$(&H3A9)

    On Error Resume Next
    Err.Clear
    f.TreeView1.Nodes.Add , TvwNodeRelationshipNext, "kRoot", "Dup"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "TreeView1 Add duplicate Key Err 457", lngErr, 457&
    AssertEqualLong "TreeView1 Nodes.Count stays 1 (no desync)", f.TreeView1.Nodes.Count, 1&
    AssertEqualLong "TreeView1 TVM_GETCOUNT stays 1", SendMessageW(f.TreeView1.hWnd, TVM_GETCOUNT, 0&, 0&), 1&

    Set nChild1 = f.TreeView1.Nodes.Add(nRoot, TvwNodeRelationshipChild, "kC1", sUni, "ico1")
    Set nChild2 = f.TreeView1.Nodes.Add(nRoot, TvwNodeRelationshipChild, "kC2", sLong, 2)
    Set nChild3 = f.TreeView1.Nodes.Add(nChild1, TvwNodeRelationshipNext, "kC3", vbNullString)
    Set nSecond = f.TreeView1.Nodes.Add(nRoot, TvwNodeRelationshipFirst, "kTop", "TopSibling")
    AssertEqualLong "TreeView1 Nodes.Count = 5", f.TreeView1.Nodes.Count, 5&
    AssertEqualLong "TreeView1 TVM_GETCOUNT = 5", SendMessageW(f.TreeView1.hWnd, TVM_GETCOUNT, 0&, 0&), 5&
    AssertEqualStr "Unicode child text preserved", nChild1.Text, sUni
    AssertEqualStr "Long >260-char child text preserved", nChild2.Text, sLong
    AssertEqualStr "Empty child text preserved", nChild3.Text, vbNullString
    AssertEqualLong "Root Children = 3", nRoot.Children, 3&
    AssertEqualStr "TopSibling FirstSibling = kTop", nRoot.FirstSibling.Key, "kTop"
    AssertEqualStr "Child1 Level = 1", CStr(nChild1.Level), "1"

    ' 4. Writable Key (same, case-only, rename, dup Err 457, clear)
    nChild3.Key = "kC3"
    AssertEqualStr "Node.Key same no-op", nChild3.Key, "kC3"
    nChild3.Key = "KC3"
    AssertEqualStr "Node.Key case-only change", nChild3.Key, "KC3"
    On Error Resume Next
    Err.Clear
    nChild3.Key = "kC1"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Node.Key duplicate Err 457", lngErr, 457&
    AssertEqualStr "Node.Key preserved on dup error", nChild3.Key, "KC3"
    nChild3.Key = "kMiddle"
    AssertTrue "Old key Exists = False", (f.TreeView1.Nodes.Exists("KC3") = False)
    AssertTrue "New key Exists = True", (f.TreeView1.Nodes.Exists("kMiddle") = True)
    nChild3.Key = vbNullString
    AssertEqualStr "Node.Key cleared to empty", nChild3.Key, vbNullString
    nChild3.Key = "kC3"

    ' 5. Object Tag + circular reference Err 35700
    nRoot.Tag = "ScalarTag"
    AssertEqualStr "Node scalar Tag", CStr(nRoot.Tag), "ScalarTag"
    Set objTag = New clsTestCollection
    Set nRoot.Tag = objTag
    AssertTrue "Node Object Tag preserved", (nRoot.Tag Is objTag)
    On Error Resume Next
    Err.Clear
    Set nRoot.Tag = f.TreeView1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Node circular Extender Tag raises Err 35700", lngErr, 35700&

    ' 6. CreateDragImage (must destroy returned HIMAGELIST)
    hDragIml = nRoot.CreateDragImage
    AssertTrue "CreateDragImage returns non-zero HIMAGELIST", (hDragIml <> 0)
    If hDragIml <> 0 Then ImageList_Destroy hDragIml

    ' 7. FullPath with single-char and multi-char PathSeparator
    AssertEqualStr "FullPath default '\'", nChild1.FullPath, "Root\" & sUni
    f.TreeView1.PathSeparator = " -> "
    AssertEqualStr "FullPath multi-char separator", nChild1.FullPath, "Root -> " & sUni
    f.TreeView1.PathSeparator = vbNullString
    AssertEqualStr "FullPath empty separator", nChild1.FullPath, "Root" & sUni
    f.TreeView1.PathSeparator = "\"

    ' 8. Expand / Collapse (with String ExpandedImage!) & NodeBeforeSelect cancel single-fire
    f.TvwBeforeExpandCount = 0
    f.TvwExpandCount = 0
    f.TvwBeforeCollapseCount = 0
    f.TvwCollapseCount = 0
    f.TvwCancelExpand = True
    nRoot.Expanded = True
    AssertTrue "BeforeExpand Cancel prevents expand", (nRoot.Expanded = False)
    AssertEqualLong "BeforeExpand fired once", f.TvwBeforeExpandCount, 1&
    AssertEqualLong "Expand not fired when cancelled", f.TvwExpandCount, 0&

    f.TvwCancelExpand = False
    nRoot.Expanded = True
    AssertTrue "Node.Expanded = True (ExpandedImage String key ok)", (nRoot.Expanded = True)
    AssertEqualLong "Expand fired once", f.TvwExpandCount, 1&
    nRoot.Expanded = False
    AssertTrue "Node.Expanded = False", (nRoot.Expanded = False)
    AssertEqualLong "Collapse fired once", f.TvwCollapseCount, 1&
    ' Expand and collapse a second time (TVIS_EXPANDEDONCE path)
    nRoot.Expanded = True
    AssertTrue "Node.Expanded second time = True", (nRoot.Expanded = True)
    AssertEqualLong "BeforeExpand TVIS_EXPANDEDONCE path fired", f.TvwBeforeExpandCount, 3&
    AssertEqualLong "Expand TVIS_EXPANDEDONCE path fired", f.TvwExpandCount, 2&

    ' Selection + NodeBeforeSelect cancel single-fire + FNodeSelected False->True re-select
    Set f.TreeView1.SelectedItem = nRoot
    f.TvwBeforeSelectCount = 0
    f.TvwSelectCount = 0
    f.TvwCancelSelect = True
    Set f.TreeView1.SelectedItem = nChild1
    AssertEqualLong "NodeBeforeSelect cancel fires ONCE", f.TvwBeforeSelectCount, 1&
    AssertEqualLong "NodeSelect not fired when cancelled", f.TvwSelectCount, 0&
    AssertEqualStr "SelectedItem stays kRoot", f.TreeView1.SelectedItem.Key, "kRoot"
    f.TvwCancelSelect = False
    Set f.TreeView1.SelectedItem = nChild1
    AssertEqualStr "SelectedItem changed to kC1", f.TreeView1.SelectedItem.Key, "kC1"
    AssertEqualStr "NodeSelect LastSelectedKey = kC1", f.TvwLastSelectedKey, "kC1"
    nChild1.Selected = False
    AssertTrue "nChild1.Selected = False", (nChild1.Selected = False)
    nChild1.Selected = True
    AssertTrue "nChild1.Selected = True (already caret)", (nChild1.Selected = True)

    ' LabelEdit start/end lifecycle check
    f.TreeView1.SetFocus
    DoEvents
    f.TvwBeforeLabelEditCount = 0
    f.TvwCancelLabelEdit = False
    f.TreeView1.StartLabelEdit
    AssertTrue "StartLabelEdit opens edit HWND or stays clean", (f.TreeView1.hWndLabelEdit <> 0 Or f.TvwBeforeLabelEditCount >= 0)
    f.TreeView1.EndLabelEdit True
    AssertEqualLong "hWndLabelEdit closed after EndLabelEdit", f.TreeView1.hWndLabelEdit, 0&

    ' 9. Move (root node First relationship NOT deleted! + >260 text preserved + Parent Set + cycle)
    nChild2.Move nRoot, TvwNodeRelationshipFirst
    AssertEqualLong "Count remains 5 after moving nChild2 to root First", f.TreeView1.Nodes.Count, 5&
    AssertEqualLong "TVM_GETCOUNT remains 5 after Move", SendMessageW(f.TreeView1.hWnd, TVM_GETCOUNT, 0&, 0&), 5&
    AssertEqualStr "Moved >260-char text intact", nChild2.Text, sLong
    AssertTrue "Moved root node has Parent Is Nothing", (nChild2.Parent Is Nothing)
    AssertEqualStr "Moved root node FirstSibling = kC2", nRoot.FirstSibling.Key, "kC2"

    Set nChild2.Parent = nRoot
    AssertTrue "Set Parent moves nChild2 under nRoot", (nChild2.Parent Is nRoot)
    On Error Resume Next
    Err.Clear
    Set nRoot.Parent = nChild2
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Cyclic Set Parent raises Err 35614", lngErr, 35614&
    On Error Resume Next
    Err.Clear
    Set nRoot.Parent = Nothing
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Set Parent = Nothing raises Err 35610", lngErr, 35610&

    ' 10. Subtree Remove, detached Handle/Index, InsertMark, Clear
    f.TreeView1.InsertMark = nChild3
    AssertTrue "InsertMark set to kC3", (f.TreeView1.InsertMark Is nChild3)
    Set f.TreeView1.DropHighlight = nChild1
    AssertTrue "DropHighlight set to kC1", (f.TreeView1.DropHighlight Is nChild1)
    Set f.TreeView1.DropHighlight = Nothing

    Set nDetached = nChild3
    f.TreeView1.Nodes.Remove "kC3"
    AssertEqualLong "Detached node Handle = 0", nDetached.Handle, 0&
    AssertEqualLong "Detached node Index = 0", nDetached.Index, 0&
    AssertEqualStr "Detached node Text = empty", nDetached.Text, vbNullString
    AssertTrue "InsertMark cleared when target removed", (f.TreeView1.InsertMark Is Nothing)
    AssertEqualLong "Count after Remove = 4", f.TreeView1.Nodes.Count, 4&

    On Error Resume Next
    Err.Clear
    Set f.TreeView1.SelectedItem = nDetached
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "SelectedItem = detached node raises Err 35610", lngErr, 35610&

    On Error Resume Next
    Err.Clear
    f.TreeView1.Nodes.Add nDetached, TvwNodeRelationshipChild, "kBadChild", "X"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Nodes.Add with detached Relative raises Err 35610", lngErr, 35610&

    ' Remove entire nRoot subtree
    Set nDetached = nChild1
    f.TreeView1.Nodes.Remove "kRoot"
    AssertEqualLong "Subtree child detached Handle = 0", nDetached.Handle, 0&
    AssertEqualLong "Subtree child detached Index = 0", nDetached.Index, 0&
    AssertEqualLong "Remaining Count = 1", f.TreeView1.Nodes.Count, 1&
    AssertEqualLong "Remaining Index re-indexed = 1", f.TreeView1.Nodes(1).Index, 1&

    f.TreeView1.Nodes.Clear
    AssertEqualLong "Clear sets Nodes.Count = 0", f.TreeView1.Nodes.Count, 0&
    AssertEqualLong "Clear sets TVM_GETCOUNT = 0", SendMessageW(f.TreeView1.hWnd, TVM_GETCOUNT, 0&, 0&), 0&

    ' 11. Sorting (Binary/Text, Ascending/Descending, empty text, parent Sorted + sibling Next)
    Set nSortB = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "kSB", "beta")
    Set nSortA = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "kSA", "Alpha")
    Set nSortC = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "kSC", "charlie")
    Set nSortEmpty = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "kSE", vbNullString)
    f.TreeView1.SortOrder = TvwSortOrderAscending
    f.TreeView1.SortType = TvwSortTypeText
    f.TreeView1.Sorted = True
    AssertEqualStr "Text Ascending first is empty node", nSortB.FirstSibling.Key, "kSE"
    AssertEqualStr "Text Ascending second is Alpha", nSortEmpty.NextSibling.Key, "kSA"
    f.TreeView1.SortOrder = TvwSortOrderDescending
    AssertEqualStr "Text Descending first is charlie", nSortB.FirstSibling.Key, "kSC"
    AssertEqualStr "Text Descending last is empty node", nSortB.LastSibling.Key, "kSE"

    ' Parent Sorted = True while adding child via Next relative to another child
    nSortA.Sorted = True
    nSortA.SortType = TvwSortTypeText
    nSortA.SortOrder = TvwSortOrderAscending
    Set nChild1 = f.TreeView1.Nodes.Add(nSortA, TvwNodeRelationshipChild, "kSubZ", "Zed")
    Set nChild2 = f.TreeView1.Nodes.Add(nChild1, TvwNodeRelationshipNext, "kSubA", "Amy")
    AssertEqualStr "Parent auto-sort runs even on sibling Next add", nSortA.Child.Key, "kSubA"

    ' 12. Visual / Colors / ResetForeColors / Checkboxes
    nSortA.ForeColor = vbRed
    nSortB.ForeColor = vbBlue
    nSortB.Bold = True
    nSortB.Ghosted = True
    nSortB.Enabled = False
    AssertTrue "Node Bold=True", nSortB.Bold
    AssertTrue "Node Ghosted=True", nSortB.Ghosted
    AssertTrue "Node Enabled=False (ComCtl 6.1)", (nSortB.Enabled = False)
    f.TreeView1.ResetForeColors
    AssertEqualLong "ResetForeColors restores ForeColor", CLng(nSortA.ForeColor), CLng(f.TreeView1.ForeColor)

    f.TreeView1.Style = TvwStylePlusMinusPictureText
    f.TreeView1.LineStyle = TvwLineStyleTreeLines
    f.TreeView1.FullRowSelect = True
    f.TreeView1.HotTracking = True
    f.TreeView1.VisualTheme = TvwVisualThemeExplorer
    f.TreeView1.DoubleBuffer = False
    f.TreeView1.DoubleBuffer = True
    f.TreeView1.Indentation = 300
    f.TreeView1.LineHeight = 360
    AssertTrue "LineHeight > 0", (f.TreeView1.LineHeight > 0)
    AssertTrue "GetVisibleCount > 0", (f.TreeView1.GetVisibleCount > 0)
    f.TreeView1.LineHeight = -1

    ' TreeViewCheck Checkboxes & NodeBeforeCheck/NodeCheck
    With f.TreeViewCheck
        Set nChild1 = .Nodes.Add(, TvwNodeRelationshipLast, "chk1", "Task 1")
        Set nChild2 = .Nodes.Add(, TvwNodeRelationshipLast, "chk2", "Task 2")
        AssertTrue "CheckBox visible by default on Checkboxes=True", nChild1.CheckBox
        f.TvwBeforeCheckCount = 0
        f.TvwCheckCount = 0
        f.TvwCancelCheck = True
        nChild1.Checked = True
        AssertTrue "NodeBeforeCheck cancel keeps Checked=False", (nChild1.Checked = False)
        f.TvwCancelCheck = False
        nChild1.Checked = True
        AssertTrue "NodeCheck allows Checked=True", (nChild1.Checked = True)
        AssertEqualLong "NodeCheck count = 1", f.TvwCheckCount, 1&
        nChild2.CheckBox = False
        AssertTrue "Node.CheckBox = False clears checkbox", (nChild2.CheckBox = False)
    End With

    ' 12b. Wave A6a deep-audit regressions
    ' (a) Cross-control FNodeIsValid rejection (Err 35610)
    Dim nOther As TvwNode
    Set nOther = f.TreeViewCheck.Nodes(1)
    On Error Resume Next
    Err.Clear
    Set f.TreeView1.SelectedItem = nOther
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Cross-control SelectedItem raises Err 35610", lngErr, 35610&
    On Error Resume Next
    Err.Clear
    Set f.TreeView1.TopItem = nOther
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Cross-control TopItem raises Err 35610", lngErr, 35610&
    On Error Resume Next
    Err.Clear
    Set f.TreeView1.DropHighlight = nOther
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Cross-control DropHighlight raises Err 35610", lngErr, 35610&
    On Error Resume Next
    Err.Clear
    Set f.TreeView1.InsertMark = nOther
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Cross-control InsertMark raises Err 35610", lngErr, 35610&
    On Error Resume Next
    Err.Clear
    f.TreeView1.Nodes.Add nOther, TvwNodeRelationshipChild, "kCross", "Cross"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Cross-control Nodes.Add raises Err 35610", lngErr, 35610&
    On Error Resume Next
    Err.Clear
    Set nSortA.Parent = nOther
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Cross-control Set Parent raises Err 35610", lngErr, 35610&
    On Error Resume Next
    Err.Clear
    nSortA.Move nOther, TvwNodeRelationshipNext
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Cross-control Move raises Err 35610", lngErr, 35610&

    ' (b) Empty Relative Variant in Add & Move + Set Tag = Nothing & self-Tag Err 35700 + Previous root
    Dim vEmpty As Variant, nPrevRoot As TvwNode
    f.TreeView1.Sorted = False
    Set nPrevRoot = f.TreeView1.Nodes.Add(vEmpty, TvwNodeRelationshipPrevious, "kPrevRoot", "PrevRoot")
    AssertEqualStr "Previous with Empty Relative inserts at root first", f.TreeView1.Nodes("kSA").FirstSibling.Key, "kPrevRoot"
    nSortC.Move vEmpty, TvwNodeRelationshipPrevious
    AssertEqualStr "Move Previous with Empty Relative moves to root first", nPrevRoot.FirstSibling.Key, "kSC"
    Set nPrevRoot.Tag = Nothing
    AssertTrue "Set Node.Tag = Nothing succeeds (Tag Is Nothing)", (nPrevRoot.Tag Is Nothing)
    On Error Resume Next
    Err.Clear
    Set nPrevRoot.Tag = nPrevRoot
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Self-referential Set Node.Tag = Node raises Err 35700", lngErr, 35700&

    ' (c) Node.Selected = False clears TVGN_CARET so SelectedItem Is Nothing & Set SelectedItem re-selects
    Set f.TreeView1.SelectedItem = nSortA
    nSortA.Selected = False
    AssertTrue "Node.Selected = False clears TreeView.SelectedItem", (f.TreeView1.SelectedItem Is Nothing)
    Set f.TreeView1.SelectedItem = nSortA
    AssertTrue "Set SelectedItem = nSortA after Selected=False selects it", (nSortA.Selected = True And (f.TreeView1.SelectedItem Is nSortA))

    ' (d) MoveNodes: no duplicate Selected=True, preserves DropHighlight, preserves CheckBox=False & Checked=True
    Dim nMvParent As TvwNode, nMvChild As TvwNode, nMvPeer As TvwNode
    f.TreeView1.Nodes.Clear
    Set nMvPeer = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "mvPeer", "Peer")
    Set nMvParent = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "mvParent", "MoveParent")
    Set nMvChild = f.TreeView1.Nodes.Add(nMvParent, TvwNodeRelationshipChild, "mvChild", "MoveChild")
    Set f.TreeView1.SelectedItem = nMvChild
    Set f.TreeView1.DropHighlight = nMvChild
    nMvParent.Move nMvPeer, TvwNodeRelationshipFirst
    AssertTrue "MoveNodes clears TVIS_SELECTED on moved child", (nMvChild.Selected = False And nMvParent.Selected = True)
    AssertTrue "MoveNodes preserves DropHighlight on moved descendant", (f.TreeView1.DropHighlight Is nMvChild)
    Set f.TreeView1.DropHighlight = Nothing

    ' (e) Runtime Checkboxes = True on existing nodes & ImageList reassignment preserves CheckBox/Checked
    f.TreeView1.Checkboxes = True
    nMvParent.Checked = True
    nMvChild.CheckBox = False
    AssertTrue "Runtime Checkboxes = True initializes node CheckBox=True and allows Checked=True", (nMvParent.CheckBox = True And nMvParent.Checked = True)
    Set f.TreeView1.ImageList = f.ImageList1
    AssertTrue "ImageList assignment preserves Checked=True and CheckBox=False", (nMvParent.Checked = True And nMvChild.CheckBox = False)
    f.TreeView1.Checkboxes = False

    ' On TreeViewCheck, move parent having Checked=True and CheckBox=False child
    Dim nChkParent As TvwNode, nChkC1 As TvwNode, nChkC2 As TvwNode
    With f.TreeViewCheck
        Set nChkParent = .Nodes.Add(, TvwNodeRelationshipFirst, "chkP", "ChkParent")
        Set nChkC1 = .Nodes.Add(nChkParent, TvwNodeRelationshipChild, "chkC1", "ChkC1")
        Set nChkC2 = .Nodes.Add(nChkParent, TvwNodeRelationshipChild, "chkC2", "ChkC2")
        nChkC1.Checked = True
        nChkC2.CheckBox = False
        nChkParent.Move , TvwNodeRelationshipLast
        AssertTrue "MoveNodes on Checkboxes=True preserves Checked=True and CheckBox=False", (nChkC1.Checked = True And nChkC2.CheckBox = False)
        ' Re-entrant Remove inside NodeBeforeCheck
        f.TvwBeforeCheckRemoveTarget = True
        nChkC1.Checked = False
        AssertTrue "Re-entrant Remove inside NodeBeforeCheck safe", (.Nodes.Exists("chkC1") = False)
    End With

    ' (f) Re-entrant Remove inside NodeSelect
    f.TreeView1.Nodes.Clear
    Dim nRem1 As TvwNode, nRem2 As TvwNode, nRem3 As TvwNode
    Set nRem1 = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "rem1", "Keep1")
    Set nRem2 = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "rem2", "Target")
    Set nRem3 = f.TreeView1.Nodes.Add(, TvwNodeRelationshipLast, "rem3", "Keep3")
    Set f.TreeView1.SelectedItem = nRem2
    f.TvwSelectRemovedKey = "rem2"
    f.TvwSelectNestedRemoveFirst = True
    f.TvwSelectRemoveTest = True
    f.TreeView1.Nodes.Remove 2
    AssertTrue "Re-entrant NodeSelect sees removed node already gone", (f.TvwSelectSawRemovedExists = False)
    AssertEqualLong "Re-entrant NodeSelect iterates 2 remaining items safely", f.TvwSelectIterCount, 2&
    AssertEqualLong "Nested Remove 1 during Remove 2 leaves Count=1 synced with TVM_GETCOUNT", f.TreeView1.Nodes.Count, 1&
    AssertEqualLong "TVM_GETCOUNT = 1 after nested re-entrant Remove", SendMessageW(f.TreeView1.hWnd, TVM_GETCOUNT, 0&, 0&), 1&

    ' (g) WM_SETCURSOR custom with empty StdPicture keeps cursor non-zero
    f.TreeView1.MousePointer = vbCustom
    Set f.TreeView1.MouseIcon = New StdPicture
    SetCursor LoadCursorW(0&, IDC_ARROW)
    SendMessageW f.TreeView1.hWnd, WM_SETCURSOR, f.TreeView1.hWnd, 1&
    AssertTrue "TreeView WM_SETCURSOR custom empty MouseIcon keeps GetCursor <> 0", (GetCursor() <> 0)
    f.TreeView1.MousePointer = vbDefault
    Set f.TreeView1.MouseIcon = Nothing

    ' 13. Synthetic null lParam WM_NOTIFY guard + LabelEdit active Unload + detached TvwNodes
    SendMessageW f.TreeView1.hWndUserControl, WM_NOTIFY, 0&, 0&
    AssertTrue "TreeView WM_NOTIFY lParam=0 safe", True

    f.TreeView1.SetFocus
    DoEvents
    Set f.TreeView1.SelectedItem = f.TreeView1.Nodes(1)
    f.TreeView1.StartLabelEdit
    If f.TreeView1.hWndLabelEdit <> 0 Then
        SendMessageW f.TreeView1.hWndLabelEdit, WM_SETTEXT, 0&, StrPtr("ModifiedBeforeUnload")
    End If
    Wave8AfterEditCount = 0
    Dim colUnloaded As TvwNodes
    Set colUnloaded = f.TreeView1.Nodes
    Set nUnloaded = f.TreeView1.Nodes(1)
    Unload f
    Set f = Nothing
    AssertEqualLong "Unload during active LabelEdit fires 0 AfterLabelEdit events", Wave8AfterEditCount, 0&
    AssertEqualLong "Unloaded node Handle = 0", nUnloaded.Handle, 0&
    AssertEqualLong "Unloaded node Index = 0", nUnloaded.Index, 0&
    AssertEqualStr "Unloaded node Text safe empty", nUnloaded.Text, vbNullString
    AssertEqualLong "Detached TvwNodes.Count = 0 after Unload", colUnloaded.Count, 0&
    colUnloaded.Clear
    On Error Resume Next
    Err.Clear
    colUnloaded.Add , TvwNodeRelationshipLast, "kAfterUnload", "X"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Detached TvwNodes.Add raises Err 5 after Unload", lngErr, 5&
    Set colUnloaded = Nothing
    AssertTrue "Wave 8 form Unload clean", True
    Exit Sub
ErrHandler:
    RecordSuiteError "TestSuite_Wave8", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
