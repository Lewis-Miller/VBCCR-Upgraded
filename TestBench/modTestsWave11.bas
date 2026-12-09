Attribute VB_Name = "modTestsWave11"
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowLongW Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As Long, ByVal lpClassName As Long, ByVal nMaxCount As Long) As Long
Private Declare Function LoadIconW Lib "user32" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Private Declare Function CopyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long

Private Const WM_SETCURSOR As Long = &H20
Private Const GWL_STYLE As Long = (-16)
Private Const LVS_NOCOLUMNHEADER As Long = &H4000&
Private Const WM_NOTIFY As Long = &H4E
Private Const HTCLIENT As Long = 1
Private Const IDC_ARROW As Long = 32512&
Private Const LVM_FIRST As Long = &H1000
Private Const LVM_GETITEMRECT As Long = (LVM_FIRST + 14)
Private Const LVM_SUBITEMHITTEST As Long = (LVM_FIRST + 57)
Private Const LVM_GETGROUPCOUNT As Long = (LVM_FIRST + 152)
Private Const LVM_GETGROUPINFO As Long = (LVM_FIRST + 149)
Private Const LVGF_TITLEIMAGE As Long = &H1000
Private Const LVIF_TEXT As Long = &H1
Private Const LVIF_STATE As Long = &H8
Private Const LVIS_SELECTED As Long = &H2
Private Const LVIS_STATEIMAGEMASK As Long = &HF000&
Private Const LVIR_BOUNDS As Long = 0
Private Const LVIR_ICON As Long = 1
Private Const LVHT_ONITEMSTATEICON As Long = &H8
Private Const LVFI_PARAM As Long = &H1
Private Const LVFI_PARTIAL As Long = &H8
Private Const NM_FIRST As Long = 0
Private Const NM_CLICK As Long = (NM_FIRST - 2)
Private Const NM_DBLCLK As Long = (NM_FIRST - 3)
Private Const NM_RCLICK As Long = (NM_FIRST - 5)
Private Const LVN_FIRST As Long = (-100)
Private Const LVN_ITEMCHANGED As Long = (LVN_FIRST - 1)
Private Const LVN_GETDISPINFOA_OR_W As Long = (LVN_FIRST - 77) ' LVN_GETDISPINFOW
Private Const LVN_ODFINDITEMW As Long = (LVN_FIRST - 79)
Private Const LVN_GETINFOTIPW As Long = (LVN_FIRST - 58)
Private Const LVN_GETEMPTYMARKUP As Long = (LVN_FIRST - 87)
Private Const TTN_FIRST As Long = (-520)
Private Const TTN_GETDISPINFOW As Long = (TTN_FIRST - 10)
Private Const LVM_GETTOOLTIPS As Long = (LVM_FIRST + 78)
Private Const IDI_APPLICATION As Long = 32512&
Private Const IDI_ASTERISK As Long = 32516&

Private Type NMHDR
    hWndFrom As Long
    IDFrom As Long
    Code As Long
End Type

Private Type LVITEM_W
    Mask As Long
    iItem As Long
    iSubItem As Long
    State As Long
    StateMask As Long
    pszText As Long
    cchTextMax As Long
    iImage As Long
    lParam As Long
    iIndent As Long
End Type

Private Type NMLISTVIEW_T
    hdr As NMHDR
    iItem As Long
    iSubItem As Long
    uNewState As Long
    uOldState As Long
    uChanged As Long
    PTActionX As Long
    PTActionY As Long
    lParam As Long
End Type

Private Type NMLVDISPINFO_T
    hdr As NMHDR
    Item As LVITEM_W
End Type

Private Type NMLVGETINFOTIP_T
    hdr As NMHDR
    dwFlags As Long
    pszText As Long
    cchTextMax As Long
    iItem As Long
    iSubItem As Long
    lParam As Long
End Type

Private Type LVGROUP_ICON
    cbSize As Long
    Mask As Long
    pszHeader As Long
    cchHeader As Long
    pszFooter As Long
    cchFooter As Long
    iGroupId As Long
    StateMask As Long
    State As Long
    uAlign As Long
    pszSubtitle As Long
    cchSubtitle As Long
    pszTask As Long
    cchTask As Long
    pszDescriptionTop As Long
    cchDescriptionTop As Long
    pszDescriptionBottom As Long
    cchDescriptionBottom As Long
    iTitleImage As Long
    iExtendedImage As Long
    iFirstItem As Long
    cItems As Long
    pszSubsetTitle As Long
    cchSubsetTitle As Long
End Type

Private Type NMLVEMPTYMARKUP_T
    hdr As NMHDR
    dwFlags As Long
    szMarkup(0 To ((2084 * 2) - 1)) As Byte
End Type

Private Type RECT_L
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type POINT_L
    X As Long
    Y As Long
End Type

Private Type LVHITTESTINFO_T
    PT As POINT_L
    Flags As Long
    iItem As Long
    iSubItem As Long
    iGroup As Long
End Type

Private Type NMITEMACTIVATE_T
    hdr As NMHDR
    iItem As Long
    iSubItem As Long
    uNewState As Long
    uOldState As Long
    uChanged As Long
    PTAction As POINT_L
    lParam As Long
    uKeyFlags As Long
End Type

Private Type LVFINDINFO_T
    Flags As Long
    psz As Long
    lParam As Long
    PT As POINT_L
    vkDirection As Long
End Type

Private Type NMLVFINDITEM_T
    hdr As NMHDR
    iStart As Long
    LVFI As LVFINDINFO_T
End Type

Public Sub TestSuite_Wave11()
    On Error GoTo ErrHandler
    Dim f As frmWave11
    Dim hIcon1 As Long, hIcon2 As Long, hIconBig As Long
    Dim oPic1 As IPictureDisp, oPic2 As IPictureDisp, oPicBig As IPictureDisp
    Dim hScreenDC As Long, hBmp As Long, oBmpPic As IPictureDisp
    Dim c1 As LvwColumnHeader, c2 As LvwColumnHeader, c3 As LvwColumnHeader, cDetached As LvwColumnHeader, cUnloaded As LvwColumnHeader
    Dim it1 As LvwListItem, it2 As LvwListItem, it3 As LvwListItem, it4 As LvwListItem
    Dim itDetached As LvwListItem, itUnloaded As LvwListItem, itHit As LvwListItem
    Dim sub1 As LvwListSubItem, sub2 As LvwListSubItem
    Dim grp1 As LvwGroup, grp2 As LvwGroup, grp3 As LvwGroup, grpDetached As LvwGroup, grpUnloaded As LvwGroup
    Dim objTag As clsTestCollection
    Dim sUni As String, sLong As String, sClass As String
    Dim lngLen As Long, lngErr As Long, lngCount As Long, i As Long
    Dim sngW As Single, sngH As Single
    Dim bAfter As Boolean
    Dim oIndices As Collection
    Dim vItemsSaved As LvwVirtualListItems, vItemSaved As LvwVirtualListItem
    Dim itVirtSaved As LvwListItem, subsSaved As LvwListSubItems

    LogLine vbNullString
    LogLine "--- Suite 15: Wave 11 Control (ListView) ---"

    Set f = New frmWave11
    Load f
    f.Show
    DoEvents

    sUni = "Lvw-" & ChrW$(&H3B1) & ChrW$(&H3B2) & ChrW$(&H2713)
    sLong = String$(310, "L") & "-End"

    ' 1. Creation & View/Header Subclass Attachment
    AssertTrue "ListView1.hWnd <> 0", (f.ListView1.hWnd <> 0)
    AssertTrue "ListView1.hWndUserControl <> 0", (f.ListView1.hWndUserControl <> 0)
    AssertTrue "ListViewVirtual.hWnd <> 0", (f.ListViewVirtual.hWnd <> 0)
    sClass = String$(64, vbNullChar)
    lngLen = GetClassNameW(f.ListView1.hWnd, StrPtr(sClass), 64)
    If lngLen > 0 Then sClass = Left$(sClass, lngLen) Else sClass = vbNullString
    AssertEqualStr "ListView class name", sClass, "SysListView32"

    f.ListView1.View = LvwViewReport
    AssertTrue "ListView1.hWndHeader <> 0 in Report view", (f.ListView1.hWndHeader <> 0)
    AssertTrue "EnsureHeaderHandle subclass attached", SubclassIsAttached(f.ListView1.hWndHeader, f.ListView1.object)

    ' 2. ImageLists Assignment & Runtime Timer Race Safety
    hIconBig = CopyIcon(LoadIconW(0&, IDI_APPLICATION))
    If hIconBig <> 0 Then
        Set oPicBig = PictureFromHandle(hIconBig, vbPicTypeIcon)
        If oPicBig Is Nothing Then DestroyIcon hIconBig
    End If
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
    If Not oPicBig Is Nothing Then f.ImageList1.ListImages.Add 1, "big1", oPicBig
    If Not oPic1 Is Nothing Then f.ImageList2.ListImages.Add 1, "sm1", oPic1
    If Not oPic2 Is Nothing Then f.ImageList2.ListImages.Add 2, "sm2", oPic2

    Set f.ListView1.Icons = f.ImageList1
    Set f.ListView1.SmallIcons = f.ImageList2
    Set f.ListView1.ColumnHeaderIcons = f.ImageList2
    Set f.ListView1.GroupIcons = f.ImageList2
    AssertTrue "Icons bound", (f.ListView1.Icons Is f.ImageList1)
    AssertTrue "SmallIcons bound", (f.ListView1.SmallIcons Is f.ImageList2)
    AssertTrue "ColumnHeaderIcons bound", (f.ListView1.ColumnHeaderIcons Is f.ImageList2)
    AssertTrue "GroupIcons bound", (f.ListView1.GroupIcons Is f.ImageList2)

    ' 3. ColumnHeaders: Col 0 Alignment Fix, SubItemIndex Fix, Key Rename & Atomicity
    Set c1 = f.ListView1.ColumnHeaders.Add(0, "c1", "Name", 1800, LvwColumnHeaderAlignmentRight, 1)
    Set c2 = f.ListView1.ColumnHeaders.Add(0, "c2", sLong, 1500, LvwColumnHeaderAlignmentCenter, 2)
    Set c3 = f.ListView1.ColumnHeaders.Add(0, "c3", sUni, 1400, LvwColumnHeaderAlignmentLeft)
    AssertEqualLong "Col 0 right alignment preserved on Index=0 Add", c1.Alignment, LvwColumnHeaderAlignmentRight
    AssertEqualLong "Col 1 SubItemIndex = 0", c1.SubItemIndex, 0
    AssertEqualLong "Col 2 SubItemIndex = 1", c2.SubItemIndex, 1
    AssertEqualLong "Col 3 SubItemIndex = 2", c3.SubItemIndex, 2
    AssertEqualStr "Col 2 long Text (>300 chars) round-trips", c2.Text, sLong
    AssertEqualStr "Col 3 Unicode Text round-trips", c3.Text, sUni
    c2.Text = vbNullString
    AssertEqualStr "Col 2 Text clear to empty string", c2.Text, vbNullString
    c2.Text = "Score"

    ' Key rename, case-only, duplicate rollback & clear
    c1.Key = "c1"
    AssertEqualStr "ColumnHeader.Key same-key no-op", c1.Key, "c1"
    c1.Key = "C1"
    AssertEqualStr "ColumnHeader.Key case-only rename", c1.Key, "C1"
    On Error Resume Next
    Err.Clear
    c1.Key = "c2"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ColumnHeader duplicate Key raises Err 457", lngErr, 457
    AssertEqualStr "ColumnHeader rollback preserves key", c1.Key, "C1"
    AssertTrue "ColumnHeader rollback preserves position 1", (f.ListView1.ColumnHeaders(1) Is c1)
    AssertTrue "ColumnHeader lookup by rolled-back key", (f.ListView1.ColumnHeaders("C1") Is c1)
    c1.Key = vbNullString
    AssertEqualStr "ColumnHeader key cleared", c1.Key, vbNullString
    c1.Key = "c1"

    ' Invalid column Add rolls back cleanly without orphan collection item or native column
    On Error Resume Next
    Err.Clear
    f.ListView1.ColumnHeaders.Add 0, "badcol", "Bad", -100
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ColumnHeaders.Add negative Width raises Err 380", lngErr, 380
    AssertEqualLong "ColumnHeaders.Count unchanged after rollback", f.ListView1.ColumnHeaders.Count, 3
    AssertTrue "ColumnHeaders.Exists('badcol') = False", (f.ListView1.ColumnHeaders.Exists("badcol") = False)

    ' Column props & Object Tag + circular Tag guard
    c1.SortArrow = LvwColumnHeaderSortArrowUp
    AssertEqualLong "Col SortArrow Up", c1.SortArrow, LvwColumnHeaderSortArrowUp
    c1.IconOnRight = True
    AssertTrue "Col IconOnRight = True", c1.IconOnRight
    c1.Resizable = False
    AssertTrue "Col Resizable = False", (c1.Resizable = False)
    c1.SplitButton = True
    AssertTrue "Col SplitButton = True", c1.SplitButton
    c1.CheckBox = True
    c1.Checked = True
    AssertTrue "Col Checked = True", c1.Checked
    c1.ToolTipText = "TipCol1"
    AssertEqualStr "Col ToolTipText", c1.ToolTipText, "TipCol1"
    AssertTrue "ItemFromPosition(1) is c1", (f.ListView1.ColumnHeaders.ItemFromPosition(1) Is c1)
    c1.Position = 2
    AssertTrue "ColumnHeader.Left reflects visual order after Position=2", (c1.Left > c2.Left)
    c1.Position = 1
    f.ListView1.ColumnHeaders.Add 0, "cNull", vbNullString
    AssertEqualStr "ColumnHeaders.Add vbNullString Text = empty", f.ListView1.ColumnHeaders("cNull").Text, vbNullString
    f.ListView1.ColumnHeaders.Remove "cNull"
    Set objTag = New clsTestCollection
    objTag.Add "coltag"
    Set c1.Tag = objTag
    AssertTrue "ColumnHeader Object Tag round-trips", (c1.Tag Is objTag)
    On Error Resume Next
    Err.Clear
    Set c1.Tag = f.ListView1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ColumnHeader circular Tag Extender raises Err 35700", lngErr, 35700
    On Error Resume Next
    Err.Clear
    Set c1.Tag = f.ListView1.object
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ColumnHeader circular Tag UserControl raises Err 35700", lngErr, 35700

    Set f.ListView1.SelectedColumn = c2
    AssertTrue "SelectedColumn is c2", (f.ListView1.SelectedColumn Is c2)
    Set f.ListView1.SelectedColumn = Nothing
    AssertTrue "SelectedColumn cleared to Nothing", (f.ListView1.SelectedColumn Is Nothing)

    ' Detached column safety
    Set cDetached = f.ListView1.ColumnHeaders.Add(0, "cTemp", "Temp", 800)
    f.ListView1.ColumnHeaders.Remove "cTemp"
    AssertEqualLong "Detached ColumnHeader.Index = 0", cDetached.Index, 0
    AssertEqualStr "Detached ColumnHeader.Text = empty", cDetached.Text, vbNullString
    On Error Resume Next
    Err.Clear
    Set f.ListView1.SelectedColumn = cDetached
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "SelectedColumn rejects detached ColumnHeader (Err 380)", lngErr, 380

    ' 4. ListItems & ListSubItems
    Set it1 = f.ListView1.ListItems.Add(, "k1", "Alpha", 1, 1)
    Set it2 = f.ListView1.ListItems.Add(, "k2", sLong, 1, 2)
    Set it3 = f.ListView1.ListItems.Add(, "k3", sUni, 1, 1)
    Set it4 = f.ListView1.ListItems.Add(, "k4", vbNullString)
    AssertEqualLong "ListItems.Count = 4", f.ListView1.ListItems.Count, 4
    AssertEqualStr "ListItem long Text (>300 chars) round-trips", it2.Text, sLong
    AssertEqualStr "ListItem Unicode Text round-trips", it3.Text, sUni
    AssertEqualStr "ListItem empty Text round-trips", it4.Text, vbNullString

    ' ListItem.Key FChangeKey
    it1.Key = "K1"
    AssertEqualStr "ListItem.Key case-only rename", it1.Key, "K1"
    On Error Resume Next
    Err.Clear
    it1.Key = "k2"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ListItem duplicate Key raises Err 457", lngErr, 457
    AssertEqualStr "ListItem rollback preserves key", it1.Key, "K1"
    it1.Key = vbNullString
    AssertEqualStr "ListItem key cleared", it1.Key, vbNullString
    it1.Key = "k1"

    ' ListSubItems: Add, Key, ReportIcon, Tag, Bold, ForeColor, Clear O(N)
    Set sub1 = it1.ListSubItems.Add(, "s1", "100", 1, "SubTip1")
    Set sub2 = it1.ListSubItems.Add(, "s2", "Sub2")
    AssertEqualLong "ListSubItems.Count = 2", it1.ListSubItems.Count, 2
    AssertEqualStr "ListSubItem.Text", sub1.Text, "100"
    AssertEqualStr "ListSubItem default Text property", CStr(sub1), sub1.Text
    AssertEqualLong "ListSubItem.ReportIconIndex = 1", sub1.ReportIconIndex, 1
    AssertEqualLong "ListSubItem default ReportIcon = 0", CLng(sub2.ReportIcon), 0
    sub1.Key = "S1"
    AssertEqualStr "ListSubItem.Key writable case rename", sub1.Key, "S1"
    On Error Resume Next
    Err.Clear
    sub1.Key = "s2"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ListSubItem duplicate Key raises Err 457", lngErr, 457
    Set sub1.Tag = objTag
    AssertTrue "ListSubItem Object Tag round-trips", (sub1.Tag Is objTag)
    On Error Resume Next
    Err.Clear
    Set sub1.Tag = f.ListView1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ListSubItem circular Tag raises Err 35700", lngErr, 35700
    sub1.Bold = True
    sub1.ForeColor = vbRed
    AssertTrue "ListSubItem.Bold = True", sub1.Bold
    AssertEqualLong "ListSubItem.ForeColor = vbRed", sub1.ForeColor, vbRed
    it1.ListSubItems.Clear
    AssertEqualLong "ListSubItems.Clear sets Count = 0", it1.ListSubItems.Count, 0
    AssertEqualLong "Stale ListSubItem.Index = 0", sub1.Index, 0
    AssertEqualStr "Stale ListSubItem.Text = empty", sub1.Text, vbNullString

    ' Re-add subitems for sorting test
    it1.SubItems(1) = "20"
    it2.SubItems(1) = "3"
    it3.SubItems(1) = "100"

    ' 5. GhostedIndices, SelectedIndices, CheckedIndices, InsertMark, Detached Rejection
    it1.Selected = True
    it3.Selected = True
    it2.Checked = True
    it4.Ghosted = True
    Set oIndices = f.ListView1.SelectedIndices
    AssertEqualLong "SelectedIndices.Count = 2", oIndices.Count, 2
    Set oIndices = f.ListView1.CheckedIndices
    AssertEqualLong "CheckedIndices.Count = 1", oIndices.Count, 1
    Set oIndices = f.ListView1.GhostedIndices
    AssertEqualLong "GhostedIndices fix returns 1 item", oIndices.Count, 1
    AssertEqualLong "GhostedIndices(1) = it4.Index", CLng(oIndices(1)), it4.Index

    ' InsertMark After True and False round-trip (requires non-report/non-group view)
    f.ListView1.GroupView = False
    f.ListView1.View = LvwViewIcon
    Set f.ListView1.InsertMark(True) = it2
    bAfter = False
    Set itHit = f.ListView1.InsertMark(bAfter)
    AssertTrue "InsertMark After=True item matches it2", (itHit Is it2)
    AssertTrue "InsertMark After=True flag round-trips", (bAfter = True)

    Set f.ListView1.InsertMark(False) = it1
    bAfter = True
    Set itHit = f.ListView1.InsertMark(bAfter)
    AssertTrue "InsertMark After=False item matches it1", (itHit Is it1)
    AssertTrue "InsertMark After=False flag round-trips", (bAfter = False)
    Set f.ListView1.InsertMark = Nothing
    AssertTrue "InsertMark cleared to Nothing", (f.ListView1.InsertMark(bAfter) Is Nothing)
    f.ListView1.View = LvwViewReport
    f.ListView1.GroupView = True

    Set f.ListView1.DropHighlight = it3
    AssertTrue "DropHighlight is it3", (f.ListView1.DropHighlight Is it3)
    Set f.ListView1.DropHighlight = Nothing
    Set f.ListView1.SelectionMark = it2
    AssertTrue "SelectionMark is it2", (f.ListView1.SelectionMark Is it2)

    ' Detach via Remove & reject stale item on SelectedItem / DropHighlight / InsertMark
    Set itDetached = f.ListView1.ListItems.Add(, "kTemp", "TempItem")
    f.ListView1.ListItems.Remove "kTemp"
    AssertTrue "Detached ListItem.IsAttached = False", (itDetached.Index = 0)
    On Error Resume Next
    Err.Clear
    Set f.ListView1.SelectedItem = itDetached
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "SelectedItem rejects detached ListItem (Err 380)", lngErr, 380

    ' 6. Sorting (ListViewBase.bas + IWinSubclass) incl. Empty String Logical Sort Guard
    f.ListView1.SortKey = 1
    f.ListView1.SortType = LvwSortTypeNumeric
    f.ListView1.SortOrder = LvwSortOrderAscending
    f.ListView1.Sorted = True
    AssertEqualStr "Numeric SubItem Asc places 3 before 20", f.ListView1.ListItems(2).Text, sLong
    AssertEqualStr "Numeric SubItem Asc places 100 last", f.ListView1.ListItems(4).Text, sUni

    f.ListView1.SortKey = 0
    f.ListView1.SortType = LvwSortTypeLogical
    f.ListView1.SortOrder = LvwSortOrderAscending
    AssertEqualStr "Logical Sort with empty string safe (it4 first)", f.ListView1.ListItems(1).Key, "k4"
    f.ListView1.SortOrder = LvwSortOrderDescending
    AssertEqualStr "Logical Sort Descending flips order", f.ListView1.ListItems(4).Key, "k4"
    f.ListView1.Sorted = False

    ' 7. Groups (LvwGroups + LvwGroup + IWinSubclass) & Group.Icon PropID Fix & SelectedGroup Fix
    Set grp1 = f.ListView1.Groups.Add(, "g1", "Group One", LvwGroupHeaderAlignmentLeft, "Foot 1", LvwGroupFooterAlignmentRight)
    Set grp2 = f.ListView1.Groups.Add(, "g2", "Group Two")
    Set grp3 = f.ListView1.Groups.Add(, "g3", vbNullString)
    AssertEqualLong "Groups.Count = 3", f.ListView1.Groups.Count, 3
    AssertEqualStr "Group Header round-trip", grp1.Header, "Group One"
    AssertEqualStr "Group Footer round-trip", grp1.Footer, "Foot 1"
    AssertEqualStr "Empty Group Header safe", grp3.Header, vbNullString

    ' Group.Add duplicate Key atomicity (no native group leak!)
    On Error Resume Next
    Err.Clear
    f.ListView1.Groups.Add , "g2", "DupGroup"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Groups.Add duplicate Key raises Err 457", lngErr, 457
    AssertEqualLong "Native LVM_GETGROUPCOUNT unchanged (=3) after duplicate Err 457", SendMessageW(f.ListView1.hWnd, LVM_GETGROUPCOUNT, 0, 0), 3

    ' Writable Group.Key
    grp2.Key = "G2_Renamed"
    AssertEqualStr "Group.Key writable", grp2.Key, "G2_Renamed"

    ' Group.Icon PropID vs PropIndex fix: remove grp1 so grp2 has Index=1, ID=2!
    f.ListView1.Groups.Remove "g1"
    AssertEqualLong "Removed grp1.Index = 0", grp1.Index, 0
    AssertEqualLong "Removed grp1.ID = 0", grp1.ID, 0
    AssertEqualLong "grp2 now has Index=1", grp2.Index, 1
    AssertTrue "grp2 ID > 1 after grp1 removal", (grp2.ID > 1)
    grp2.Icon = 2
    AssertEqualLong "grp2.IconIndex = 2", grp2.IconIndex, 2
    Dim lvgIcon As LVGROUP_ICON
    lvgIcon.cbSize = LenB(lvgIcon)
    lvgIcon.Mask = LVGF_TITLEIMAGE
    SendMessageW f.ListView1.hWnd, LVM_GETGROUPINFO, grp2.ID, VarPtr(lvgIcon)
    AssertEqualLong "Native LVM_GETGROUPINFO(grp2.ID) iTitleImage = 1 (PropID fix)", lvgIcon.iTitleImage, 1

    ' Assign item to group & verify ListItemIndices + SelectedGroup Nothing fix
    Set it1.Group = grp2
    AssertTrue "it1.Group Is grp2", (it1.Group Is grp2)
    AssertEqualLong "grp2.ListItemIndices.Count = 1", grp2.ListItemIndices.Count, 1
    Set f.ListView1.SelectedGroup = grp2
    AssertTrue "SelectedGroup Is grp2", (f.ListView1.SelectedGroup Is grp2)
    Set f.ListView1.SelectedGroup = Nothing
    AssertTrue "SelectedGroup cleared to Nothing (LVGF_GROUPID fix)", (f.ListView1.SelectedGroup Is Nothing)

    ' Group sorting (Binary & Logical with empty header)
    grp3.Header = "Alpha Group"
    f.ListView1.Groups.SortType = LvwSortTypeLogical
    f.ListView1.Groups.SortOrder = LvwSortOrderAscending
    f.ListView1.Groups.Sorted = True
    AssertTrue "Group sorting executes cleanly", True
    f.ListView1.Groups.Sorted = False

    ' Reject detached group
    On Error Resume Next
    Err.Clear
    Set it2.Group = grp1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "it2.Group rejects detached LvwGroup (Err 380)", lngErr, 380

    ' 8. FindItem, FindSubItem, ComputeControlSize, TextWidth, Scroll, Tile, Picture, ResetForeColors
    Set itHit = f.ListView1.FindItem(sUni, 1, False, True)
    AssertTrue "FindItem exact Unicode match", (itHit Is it3)
    Set itHit = f.ListView1.FindItem(vbNullString, 1, False, True)
    AssertTrue "FindItem empty string safe", (itHit Is it4)
    lngCount = 1
    Set itHit = f.ListView1.FindSubItem("100", 1, lngCount, False, True)
    AssertTrue "FindSubItem exact match returns it3", (itHit Is it3)
    AssertEqualLong "FindSubItem out SubItemIndex = 1", lngCount, 1

    f.ListView1.ComputeControlSize 3, sngW, sngH, 3000, 3000
    AssertTrue "ComputeControlSize returns positive size (ByVal MakeDWord fix)", (sngW > 0 And sngH > 0)
    AssertEqualLong "TextWidth empty string = 0", CLng(f.ListView1.TextWidth(vbNullString)), 0
    AssertTrue "TextWidth non-empty > 0", (f.ListView1.TextWidth("Hello") > 0)
    f.ListView1.Scroll 0, 150
    AssertTrue "Scroll executes cleanly", True

    ' Tile view & WorkAreas
    f.ListView1.View = LvwViewTile
    f.ListView1.TileViewLines = 2
    it1.TileViewIndices = Array(1, 2)
    AssertTrue "TileViewIndices IsArray", IsArray(it1.TileViewIndices)
    f.ListView1.View = LvwViewIcon
    f.ListView1.GroupView = False
    f.ListView1.WorkAreas = Array(0, 0, 200, 200)
    AssertTrue "WorkAreas IsArray", IsArray(f.ListView1.WorkAreas)
    f.ListView1.WorkAreas = Empty
    f.ListView1.GroupView = True

    ' Background Picture + clean release
    hScreenDC = GetDC(0)
    If hScreenDC <> 0 Then
        hBmp = CreateCompatibleBitmap(hScreenDC, 16, 16)
        ReleaseDC 0, hScreenDC
        If hBmp <> 0 Then
            Set oBmpPic = PictureFromHandle(hBmp, vbPicTypeBitmap)
            If oBmpPic Is Nothing Then DeleteObject hBmp
        End If
    End If
    If Not oBmpPic Is Nothing Then
        Set f.ListView1.Picture = oBmpPic
        AssertTrue "Picture assigned", (Not f.ListView1.Picture Is Nothing)
        f.ListView1.PictureWatermark = True
        AssertTrue "PictureWatermark = True", f.ListView1.PictureWatermark
        Set f.ListView1.Picture = Nothing
        AssertTrue "Picture cleared to Nothing", (f.ListView1.Picture Is Nothing)
    End If

    f.ListView1.View = LvwViewReport
    f.ListView1.ResetForeColors
    AssertEqualLong "ResetForeColors sets ForeColor back to control ForeColor", it1.ForeColor, f.ListView1.ForeColor

    ' 9. Virtual Mode (ListViewVirtual)
    f.ListViewVirtual.VirtualItemCount = 25
    AssertEqualLong "VirtualItemCount = 25", f.ListViewVirtual.VirtualItemCount, 25
    AssertEqualLong "VirtualListItems.Count = 25", f.ListViewVirtual.VirtualListItems.Count, 25
    AssertTrue "VirtualListItems.Exists(25)", f.ListViewVirtual.VirtualListItems.Exists(25)
    AssertTrue "VirtualListItems.Exists(26) = False", (f.ListViewVirtual.VirtualListItems.Exists(26) = False)
    AssertEqualStr "VirtualListItem(3).Text", f.ListViewVirtual.VirtualListItems(3).Text, "VItem-3"
    AssertEqualLong "VirtualListItem(4).Indentation", f.ListViewVirtual.VirtualListItems(4).Indentation, 1
    AssertTrue "VirtualListItem(4).Checked = True", f.ListViewVirtual.VirtualListItems(4).Checked
    Set itHit = f.ListViewVirtual.FindItem("VItem-17", 1, False, True)
    AssertTrue "Virtual FindItem finds VItem-17", (Not itHit Is Nothing)
    AssertEqualLong "Virtual FindItem Index = 17", itHit.Index, 17
    AssertTrue "Virtual FindItem callback invoked", (f.LvwVirtualFindCalls > 0)
    f.ListViewVirtual.VirtualItemCount = 0
    f.ListViewVirtual.VirtualItemCount = 10
    AssertEqualLong "VirtualItemCount 0 -> 10 round-trips", f.ListViewVirtual.VirtualItemCount, 10
    On Error Resume Next
    Err.Clear
    Set oIndices = f.ListViewVirtual.GhostedIndices
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Virtual GhostedIndices raises Err 91", lngErr, 91

    ' 10. Synthetic WM_NOTIFY Hardening & 2-byte NUL Safety
    AssertEqualLong "WM_NOTIFY lParam=0 on hWnd safe", SendMessageW(f.ListView1.hWnd, WM_NOTIFY, 0, 0), 0
    AssertEqualLong "WM_NOTIFY lParam=0 on hWndHeader safe", SendMessageW(f.ListView1.hWndHeader, WM_NOTIFY, 0, 0), 0
    AssertEqualLong "WM_NOTIFY lParam=0 on hWndUserControl safe", SendMessageW(f.ListView1.hWndUserControl, WM_NOTIFY, 0, 0), 0

    Dim nmlvBad As NMLISTVIEW_T
    nmlvBad.hdr.hWndFrom = f.ListView1.hWnd
    nmlvBad.hdr.Code = LVN_ITEMCHANGED
    nmlvBad.iItem = -1
    nmlvBad.uChanged = LVIF_STATE
    SendMessageW f.ListView1.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmlvBad)
    AssertTrue "LVN_ITEMCHANGED iItem=-1 safe", True

    ' 2-byte NUL write test on LVN_GETINFOTIP (1-WCHAR buffer)
    Dim bufCanary(0 To 1) As Integer
    Dim nmTip As NMLVGETINFOTIP_T
    it4.ToolTipText = vbNullString
    bufCanary(0) = &H1234
    bufCanary(1) = &H5678
    nmTip.hdr.hWndFrom = f.ListView1.hWnd
    nmTip.hdr.Code = LVN_GETINFOTIPW
    nmTip.iItem = it4.Index - 1
    nmTip.iSubItem = 0
    nmTip.pszText = VarPtr(bufCanary(0))
    nmTip.cchTextMax = 1
    SendMessageW f.ListView1.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmTip)
    AssertEqualLong "LVN_GETINFOTIP empty tip writes 2-byte NUL", CLng(bufCanary(0)), 0
    AssertEqualLong "LVN_GETINFOTIP empty tip does not overflow adjacent bytes", CLng(bufCanary(1)), &H5678

    ' 2-byte NUL write test on LVN_GETDISPINFO (Virtual empty text or zero buffer)
    Dim nmDisp As NMLVDISPINFO_T
    bufCanary(0) = &H1234
    bufCanary(1) = &H5678
    nmDisp.hdr.hWndFrom = f.ListView1.hWnd
    nmDisp.hdr.Code = LVN_GETDISPINFOA_OR_W
    nmDisp.Item.Mask = LVIF_TEXT
    nmDisp.Item.iItem = it4.Index - 1
    nmDisp.Item.lParam = ObjPtr(it4)
    nmDisp.Item.pszText = VarPtr(bufCanary(0))
    nmDisp.Item.cchTextMax = 1
    SendMessageW f.ListView1.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmDisp)
    AssertEqualLong "LVN_GETDISPINFO empty text writes 2-byte NUL", CLng(bufCanary(0)), 0
    AssertEqualLong "LVN_GETDISPINFO empty text does not overflow adjacent bytes", CLng(bufCanary(1)), &H5678

    ' Zero pszText/cchTextMax safety on LVN_GETDISPINFO
    nmDisp.Item.pszText = 0
    nmDisp.Item.cchTextMax = 0
    SendMessageW f.ListView1.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmDisp)
    AssertTrue "LVN_GETDISPINFO pszText=0/cchTextMax=0 safe", True

    ' LVN_GETEMPTYMARKUP NUL terminator check
    Dim nmEmpty As NMLVEMPTYMARKUP_T
    nmEmpty.hdr.hWndFrom = f.ListView1.hWnd
    nmEmpty.hdr.Code = LVN_GETEMPTYMARKUP
    AssertEqualLong "LVN_GETEMPTYMARKUP returns 1", SendMessageW(f.ListView1.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmEmpty)), 1
    AssertTrue "LVN_GETEMPTYMARKUP text length bounded & NUL terminated", (lstrlenW(VarPtr(nmEmpty.szMarkup(0))) > 0 And lstrlenW(VarPtr(nmEmpty.szMarkup(0))) < 2084)

    ' Header TTN_GETDISPINFO long tooltip pointer lifetime check (via persistent ListViewHeaderToolTipText)
    Dim hTip As Long
    hTip = SendMessageW(f.ListView1.hWnd, LVM_GETTOOLTIPS, 0, 0)
    If hTip <> 0 Then
        Dim nmTT(0 To 88) As Long ' > LenB(NMTTDISPINFO)
        nmTT(0) = hTip
        nmTT(2) = TTN_GETDISPINFOW
        SendMessageW f.ListView1.hWnd, WM_NOTIFY, 0, VarPtr(nmTT(0))
        AssertTrue "ListView tooltip TTN_GETDISPINFOW synthetic call safe", True
    End If

    ' 11. Wave A6c Regression Coverage
    ' 11a. WM_SETCURSOR with empty MouseIcon does not hide cursor
    Dim oEmptyCurPic As StdPicture
    Set oEmptyCurPic = New StdPicture
    f.ListView2.MousePointer = 99
    Set f.ListView2.MouseIcon = oEmptyCurPic
    SetCursor LoadCursorW(0&, IDC_ARROW)
    SendMessageW f.ListView2.hWnd, WM_SETCURSOR, f.ListView2.hWnd, HTCLIENT
    AssertTrue "WM_SETCURSOR with empty MouseIcon leaves cursor non-zero", (GetCursor() <> 0)
    f.ListView2.MousePointer = 0
    Set f.ListView2.MouseIcon = Nothing

    ' 11b. ColumnHeaderIcons bound before View = LvwViewReport preserves ImageList & string key
    Set f.ListView2.ColumnHeaderIcons = f.ImageList2
    f.ListView2.ColumnHeaders.Add , "hc1", "ColA", 1200, , "sm1"
    f.ListView2.View = LvwViewReport
    AssertTrue "ColumnHeaderIcons preserved across View switch to Report", (f.ListView2.ColumnHeaderIcons Is f.ImageList2)
    AssertEqualLong "ColumnHeader string key icon resolved before Report view", f.ListView2.ColumnHeaders(1).IconIndex, 1

    ' 11c. TileViewIndices (>20) safe without Err 9 (SysListView32 caps LVM_SETTILEINFO at 20 lines/columns)
    Dim arrTile22(0 To 21) As Long, idxT As Long, vTileOut As Variant
    For idxT = 0 To 21
        arrTile22(idxT) = idxT + 1
    Next idxT
    f.ListView2.View = LvwViewTile
    f.ListView2.TileViewLines = 20
    Dim itLV2 As LvwListItem
    Set itLV2 = f.ListView2.ListItems.Add(, "lv2_1", "LV2Item1")
    itLV2.TileViewIndices = arrTile22
    vTileOut = itLV2.TileViewIndices
    AssertTrue "TileViewIndices (>20) safely completes without Err 9", (IsEmpty(vTileOut) Or IsArray(vTileOut))
    itLV2.TileViewIndices = Array(1)
    vTileOut = itLV2.TileViewIndices
    AssertTrue "TileViewIndices valid array round-trips", IsArray(vTileOut)

    ' 11d. UseColumnFilterBar preserves focus on Redraw = True and skips hide/show on Redraw = False
    f.ListView2.View = LvwViewReport
    f.ListView2.SetFocus
    DoEvents
    f.ListView2.Redraw = False
    f.ListView2.UseColumnFilterBar = True
    AssertTrue "UseColumnFilterBar toggle preserves Redraw = False", (f.ListView2.Redraw = False)
    f.ListView2.Redraw = True
    f.ListView2.UseColumnFilterBar = False
    AssertEqualLong "UseColumnFilterBar toggle preserves focus on ListView2.hWnd", GetFocus(), f.ListView2.hWnd

    ' 11e. Cross-control ownership rejection
    f.ListView2.GroupView = True
    Dim grpLV2 As LvwGroup
    Set grpLV2 = f.ListView2.Groups.Add(, "lv2_g1", "LV2 Group")
    On Error Resume Next
    Err.Clear
    Set f.ListView1.SelectedItem = itLV2
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "SelectedItem rejects ListItem from another ListView (Err 380)", lngErr, 380
    On Error Resume Next
    Err.Clear
    Set f.ListView1.HotItem = itLV2
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "HotItem rejects ListItem from another ListView (Err 380)", lngErr, 380
    On Error Resume Next
    Err.Clear
    Set f.ListView1.SelectedColumn = f.ListView2.ColumnHeaders(1)
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "SelectedColumn rejects ColumnHeader from another ListView (Err 380)", lngErr, 380
    On Error Resume Next
    Err.Clear
    Set f.ListView1.SelectedGroup = grpLV2
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "SelectedGroup rejects Group from another ListView (Err 380)", lngErr, 380
    On Error Resume Next
    Err.Clear
    Set f.ListView1.ListItems(1).Group = grpLV2
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ListItem.Group rejects Group from another ListView (Err 380)", lngErr, 380

    ' 11f. LvwListSubItem stable ID across Remove and Insert + Exists error hardening
    Dim itSub As LvwListItem, sRemoved As LvwListSubItem, sSurviving As LvwListSubItem
    Set itSub = f.ListView2.ListItems.Add(, "lv2_sub", "SubOwner")
    Set sRemoved = itSub.ListSubItems.Add(, "sa", "FirstSub")
    Set sSurviving = itSub.ListSubItems.Add(, "sb", "SecondSub")
    itSub.ListSubItems.Remove 1
    AssertEqualLong "Removed ListSubItem.Index = 0 (no positional aliasing)", sRemoved.Index, 0
    AssertEqualStr "Removed ListSubItem.Text = empty", sRemoved.Text, vbNullString
    AssertEqualLong "Surviving ListSubItem shifts to Index = 1", sSurviving.Index, 1
    AssertEqualStr "Surviving ListSubItem retains Text", sSurviving.Text, "SecondSub"
    itSub.ListSubItems.Add 1, "s0", "InsertedSub"
    AssertEqualLong "Surviving ListSubItem shifts to Index = 2 after Insert", sSurviving.Index, 2
    AssertEqualStr "Surviving ListSubItem still tracks SecondSub", sSurviving.Text, "SecondSub"
    AssertTrue "ListSubItems.Exists(Empty) = False", (itSub.ListSubItems.Exists(Empty) = False)
    AssertTrue "ListSubItems.Exists(Null) = False", (itSub.ListSubItems.Exists(Null) = False)
    AssertTrue "ListSubItems.Exists(1E+30) = False", (itSub.ListSubItems.Exists(1E+30) = False)
    AssertTrue "ListItems.Exists(CDate(1)) = False (matches Item)", (f.ListView2.ListItems.Exists(CDate(1)) = False)
    On Error Resume Next
    Err.Clear
    Set itHit = f.ListView2.ListItems(1E+30)
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ListItems.Item(1E+30) raises Err 35600 (not Err 6)", lngErr, 35600

    ' 11g. Set Tag = Nothing & circular Tag guards across item/subitem/column/group
    Set itLV2.Tag = Nothing
    AssertTrue "ListItem Set Tag = Nothing succeeds", (itLV2.Tag Is Nothing)
    Set sSurviving.Tag = Nothing
    AssertTrue "ListSubItem Set Tag = Nothing succeeds", (sSurviving.Tag Is Nothing)
    Set f.ListView2.ColumnHeaders(1).Tag = Nothing
    AssertTrue "ColumnHeader Set Tag = Nothing succeeds", (f.ListView2.ColumnHeaders(1).Tag Is Nothing)
    Set grpLV2.Tag = Nothing
    AssertTrue "Group Set Tag = Nothing succeeds", (grpLV2.Tag Is Nothing)

    On Error Resume Next
    Err.Clear
    Set itLV2.Tag = itLV2
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ListItem self Tag raises Err 35700", lngErr, 35700
    On Error Resume Next
    Err.Clear
    Set itSub.Tag = sSurviving
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ListItem <-> ListSubItem Tag cycle raises Err 35700", lngErr, 35700
    On Error Resume Next
    Err.Clear
    Set sSurviving.Tag = itSub
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "ListSubItem <-> ListItem Tag cycle raises Err 35700", lngErr, 35700
    On Error Resume Next
    Err.Clear
    Set grpLV2.Tag = f.ListView2.Groups
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Group <-> Groups Tag cycle raises Err 35700", lngErr, 35700

    ' 11h. SortKey off-by-one clamp & ListViewFocusIndex focus sync after sort / remove
    Dim itS1 As LvwListItem, itS2 As LvwListItem, prevFocusCnt As Long
    f.ListView1.ListItems.Clear
    Set itS1 = f.ListView1.ListItems.Add(, "sk1", "RowB")
    itS1.SubItems(1) = "200"
    Set itS2 = f.ListView1.ListItems.Add(, "sk2", "RowA")
    itS2.SubItems(1) = "50"
    itS1.Selected = True
    f.ListView1.SortKey = 99 ' > ColumnHeaders.Count (3); clamps to 2 (col 3), set to 1 explicitly after clamp check
    f.ListView1.SortType = LvwSortTypeNumeric
    f.ListView1.SortOrder = LvwSortOrderAscending
    f.ListView1.Sorted = True
    AssertTrue "Out-of-range SortKey clamps to <= ColumnHeaders.Count - 1", (f.ListView1.SortKey <= f.ListView1.ColumnHeaders.Count - 1)
    f.ListView1.SortKey = 1
    AssertEqualStr "Numeric SubItem sort after clamp places 50 first", f.ListView1.ListItems(1).Key, "sk2"
    f.ListView1.Sorted = False
    prevFocusCnt = f.LvwItemFocusCount
    f.ListView1.ListItems.Remove f.ListView1.SelectedItem.Index
    If Not f.ListView1.SelectedItem Is Nothing Then
        AssertTrue "Focus sync after removing focused item keeps SelectedItem valid", (f.ListView1.SelectedItem.Index = 1)
    End If

    ' 11i. LVN_ITEMCHANGED bitmask (LVIF_STATE Or LVIF_TEXT) fires ItemSelect
    Dim prevSelCnt As Long
    prevSelCnt = f.LvwItemSelectCount
    nmlvBad.hdr.hWndFrom = f.ListView1.hWnd
    nmlvBad.hdr.Code = LVN_ITEMCHANGED
    nmlvBad.iItem = 0
    nmlvBad.uChanged = LVIF_STATE Or LVIF_TEXT
    nmlvBad.uNewState = LVIS_SELECTED
    nmlvBad.uOldState = 0
    SendMessageW f.ListView1.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmlvBad)
    AssertEqualLong "LVN_ITEMCHANGED with combined uChanged bitmask fires ItemSelect", f.LvwItemSelectCount, prevSelCnt + 1

    ' 11j. Virtual LVN_GETDISPINFO clears prior checkbox state bits + LVN_ODFINDITEM LVFI_PARAM / LVFI_PARTIAL
    nmDisp.hdr.hWndFrom = f.ListViewVirtual.hWnd
    nmDisp.hdr.Code = LVN_GETDISPINFOA_OR_W
    nmDisp.Item.Mask = LVIF_STATE
    nmDisp.Item.StateMask = LVIS_STATEIMAGEMASK
    nmDisp.Item.State = &H2000& ' prior IIL_CHECKED bit
    nmDisp.Item.iItem = 2 ' Index 3 -> (3 Mod 2) <> 0 -> Checked = False
    nmDisp.Item.iSubItem = 0
    SendMessageW f.ListViewVirtual.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmDisp)
    AssertEqualLong "Virtual LVN_GETDISPINFO clears prior checked bit when Checked=False", (nmDisp.Item.State And LVIS_STATEIMAGEMASK), &H1000&

    Dim nmFind As NMLVFINDITEM_T, sPart As String
    nmFind.hdr.hWndFrom = f.ListViewVirtual.hWnd
    nmFind.hdr.Code = LVN_ODFINDITEMW
    nmFind.iStart = 0
    nmFind.LVFI.Flags = LVFI_PARAM
    AssertEqualLong "LVN_ODFINDITEM non-string LVFI_PARAM returns -1 (not 0)", SendMessageW(f.ListViewVirtual.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmFind)), -1

    sPart = "VItem-5"
    nmFind.LVFI.Flags = LVFI_PARTIAL
    nmFind.LVFI.psz = StrPtr(sPart)
    AssertEqualLong "LVN_ODFINDITEM LVFI_PARTIAL without LVFI_STRING matches Index 5 (->4)", SendMessageW(f.ListViewVirtual.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmFind)), 4

    ' 11k. Virtual checkbox NM_RCLICK ignores vs NM_CLICK & NM_DBLCLK toggle
    Dim rcB As RECT_L, rcI As RECT_L, lvht As LVHITTESTINFO_T, chkX As Long, chkY As Long, foundChkPt As Boolean
    rcB.Left = LVIR_BOUNDS
    SendMessageW f.ListViewVirtual.hWnd, LVM_GETITEMRECT, 0, VarPtr(rcB)
    rcI.Left = LVIR_ICON
    SendMessageW f.ListViewVirtual.hWnd, LVM_GETITEMRECT, 0, VarPtr(rcI)
    chkY = (rcB.Top + rcB.Bottom) \ 2
    For chkX = rcB.Left + 2 To rcI.Left - 1
        lvht.PT.X = chkX
        lvht.PT.Y = chkY
        SendMessageW f.ListViewVirtual.hWnd, LVM_SUBITEMHITTEST, 0, VarPtr(lvht)
        If (lvht.Flags And LVHT_ONITEMSTATEICON) <> 0 And lvht.iSubItem = 0 Then
            foundChkPt = True
            Exit For
        End If
    Next chkX
    If foundChkPt Then
        Dim nmAct As NMITEMACTIVATE_T, prevVChk As Long
        nmAct.hdr.hWndFrom = f.ListViewVirtual.hWnd
        nmAct.iItem = 0
        nmAct.iSubItem = 0
        nmAct.PTAction.X = chkX
        nmAct.PTAction.Y = chkY
        prevVChk = f.LvwVirtualCheckCount
        nmAct.hdr.Code = NM_RCLICK
        SendMessageW f.ListViewVirtual.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmAct)
        AssertEqualLong "Virtual NM_RCLICK on checkbox does not fire ItemCheck", f.LvwVirtualCheckCount, prevVChk
        nmAct.hdr.Code = NM_CLICK
        SendMessageW f.ListViewVirtual.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmAct)
        AssertEqualLong "Virtual NM_CLICK on checkbox fires ItemCheck", f.LvwVirtualCheckCount, prevVChk + 1
        nmAct.hdr.Code = NM_DBLCLK
        SendMessageW f.ListViewVirtual.hWndUserControl, WM_NOTIFY, 0, VarPtr(nmAct)
        AssertEqualLong "Virtual NM_DBLCLK on checkbox fires ItemCheck", f.LvwVirtualCheckCount, prevVChk + 2
    End If

    ' Save virtual/subitem refs to test teardown safety after Unload f
    Set vItemsSaved = f.ListViewVirtual.VirtualListItems
    Set vItemSaved = f.ListViewVirtual.VirtualListItems(1)
    Set itVirtSaved = f.ListViewVirtual.FindItem("VItem-2", 1, False, True)
    Set subsSaved = itSub.ListSubItems

    ' 11i. ColumnHeaders PropertyBag persistence round-trip
    Dim bagEmpty As New PropertyBag, bagCols As New PropertyBag
    Dim cBag1 As LvwColumnHeader, cBag2 As LvwColumnHeader
    Dim lvObj As ListView
    Set lvObj = f.ListView2.object
    f.ListView2.AllowColumnCheckboxes = True
    f.ListView2.ColumnHeaders.Clear
    lvObj.FWriteColumnHeadersToBag bagEmpty
    f.ListView2.ColumnHeaders.Add , "tmp", "Tmp"
    f.ListView2.ColumnHeaders.Clear
    lvObj.FReadColumnHeadersFromBag bagEmpty
    AssertEqualLong "Empty ColumnHeaders PropertyBag round-trip Count = 0", f.ListView2.ColumnHeaders.Count, 0&

    Set cBag1 = f.ListView2.ColumnHeaders.Add(1, "kBag1", "First " & ChrW$(&H2605), 1800, LvwColumnHeaderAlignmentRight)
    cBag1.Tag = "tag1"
    cBag1.ToolTipText = "tip1"
    cBag1.IconOnRight = True
    cBag1.Resizable = False
    cBag1.Bold = True
    cBag1.SplitButton = True
    cBag1.CheckBox = True
    cBag1.Checked = True
    cBag1.SortArrow = LvwColumnHeaderSortArrowUp
    Set cBag2 = f.ListView2.ColumnHeaders.Add(2, "kBag2", "Second", 1200, LvwColumnHeaderAlignmentCenter)
    cBag2.Tag = "tag2"
    cBag2.ToolTipText = "tip2"
    cBag2.SortArrow = LvwColumnHeaderSortArrowDown
    lvObj.FWriteColumnHeadersToBag bagCols
    f.ListView2.ColumnHeaders.Clear
    AssertEqualLong "ColumnHeaders cleared before PropertyBag load", f.ListView2.ColumnHeaders.Count, 0&
    lvObj.FReadColumnHeadersFromBag bagCols
    AssertEqualLong "ColumnHeaders PropertyBag round-trip Count = 2", f.ListView2.ColumnHeaders.Count, 2&
    AssertEqualStr "Bag Col(1).Text Unicode", f.ListView2.ColumnHeaders(1).Text, "First " & ChrW$(&H2605)
    AssertEqualStr "Bag Col(1).Key", f.ListView2.ColumnHeaders(1).Key, "kBag1"
    AssertEqualStr "Bag Col(1).Tag", CStr(f.ListView2.ColumnHeaders(1).Tag), "tag1"
    AssertEqualStr "Bag Col(1).ToolTipText", f.ListView2.ColumnHeaders(1).ToolTipText, "tip1"
    AssertTrue "Bag Col(1).Width ~ 1800", (Abs(f.ListView2.ColumnHeaders(1).Width - 1800) < 30)
    AssertEqualLong "Bag Col(1).Alignment Right", CLng(f.ListView2.ColumnHeaders(1).Alignment), CLng(LvwColumnHeaderAlignmentRight)
    AssertTrue "Bag Col(1).IconOnRight", f.ListView2.ColumnHeaders(1).IconOnRight
    AssertTrue "Bag Col(1).Resizable = False", (f.ListView2.ColumnHeaders(1).Resizable = False)
    AssertTrue "Bag Col(1).Bold", f.ListView2.ColumnHeaders(1).Bold
    AssertEqualLong "Bag Col(1).SortArrow Up", CLng(f.ListView2.ColumnHeaders(1).SortArrow), CLng(LvwColumnHeaderSortArrowUp)
    If ComCtlsSupportLevel() >= 2 Then
        AssertTrue "Bag Col(1).SplitButton", f.ListView2.ColumnHeaders(1).SplitButton
        AssertTrue "Bag Col(1).CheckBox", f.ListView2.ColumnHeaders(1).CheckBox
        AssertTrue "Bag Col(1).Checked", f.ListView2.ColumnHeaders(1).Checked
    End If
    AssertEqualStr "Bag Col(2) lookup by key", f.ListView2.ColumnHeaders("kBag2").Text, "Second"
    AssertEqualLong "Bag Col(2).Alignment Center", CLng(f.ListView2.ColumnHeaders(2).Alignment), CLng(LvwColumnHeaderAlignmentCenter)
    AssertEqualLong "Bag Col(2).SortArrow Down", CLng(f.ListView2.ColumnHeaders(2).SortArrow), CLng(LvwColumnHeaderSortArrowDown)
    Set cBag1 = Nothing
    Set cBag2 = Nothing
    Set lvObj = Nothing

    ' ColumnHeaders View / HideColumnHeaders toggle regression checks
    f.ListView2.View = LvwViewReport
    AssertTrue "ListView2 Report View creates header handle", (f.ListView2.hWndHeader <> 0)
    AssertTrue "ListView2 Col(1).Width preserved in Report View", (Abs(f.ListView2.ColumnHeaders(1).Width - 1800) < 30)
    f.ListView2.View = LvwViewList
    f.ListView2.View = LvwViewReport
    AssertEqualLong "ListView2 ColumnHeaders.Count preserved across View switch", f.ListView2.ColumnHeaders.Count, 2&
    AssertTrue "ListView2 Col(1).Width preserved across View switch", (Abs(f.ListView2.ColumnHeaders(1).Width - 1800) < 30)
    f.ListView2.HideColumnHeaders = True
    AssertTrue "ListView2 HideColumnHeaders True sets LVS_NOCOLUMNHEADER", ((GetWindowLongW(f.ListView2.hWnd, GWL_STYLE) And LVS_NOCOLUMNHEADER) = LVS_NOCOLUMNHEADER)
    f.ListView2.HideColumnHeaders = False
    AssertTrue "ListView2 HideColumnHeaders False clears LVS_NOCOLUMNHEADER", ((GetWindowLongW(f.ListView2.hWnd, GWL_STYLE) And LVS_NOCOLUMNHEADER) = 0)

    ' 12. Focus IPAO + Clean Unload Teardown
    Set itUnloaded = f.ListView1.ListItems(1)
    Set cUnloaded = f.ListView1.ColumnHeaders(1)
    Set grpUnloaded = f.ListView1.Groups(1)
    f.ListView1.SetFocus
    DoEvents

    Unload f
    Set f = Nothing
    DoEvents

    AssertEqualLong "After Unload with active focus: ListItem detached (Index=0)", itUnloaded.Index, 0
    AssertEqualLong "After Unload with active focus: ColumnHeader detached (Index=0)", cUnloaded.Index, 0
    AssertEqualLong "After Unload with active focus: Group detached (ID=0)", grpUnloaded.ID, 0
    AssertEqualStr "After Unload: Group Header returns empty", grpUnloaded.Header, vbNullString
    AssertEqualLong "After Unload: VirtualListItems detached (Count=0)", vItemsSaved.Count, 0
    AssertEqualLong "After Unload: VirtualListItem detached (Index=0)", vItemSaved.Index, 0
    AssertEqualStr "After Unload: Virtual LvwListItem detached (Text=empty)", itVirtSaved.Text, vbNullString
    AssertTrue "After Unload: LvwListSubItems.Add safely returns Nothing", (subsSaved.Add(, , "x") Is Nothing)
    Exit Sub

ErrHandler:
    RecordSuiteError "TestSuite_Wave11", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
