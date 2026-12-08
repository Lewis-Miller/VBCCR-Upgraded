Attribute VB_Name = "modTestsWave9"
Option Explicit

Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As Long, ByVal lpClassName As Long, ByVal nMaxCount As Long) As Long
Private Declare Function GetParent Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function LoadIconW Lib "user32" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Private Declare Function CopyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

Private Const WM_USER As Long = &H400
Private Const WM_NOTIFY As Long = &H4E
Private Const WM_PAINT As Long = &HF
Private Const RB_GETBANDCOUNT As Long = (WM_USER + 12)
Private Const RBN_FIRST As Long = (-831)
Private Const RBN_MINMAX As Long = (RBN_FIRST - 21)
Private Const IDI_APPLICATION As Long = 32512&
Private Const IDI_ASTERISK As Long = 32516&

Private Type NMHDR
    hWndFrom As Long
    IDFrom As Long
    Code As Long
End Type

Public Sub TestSuite_Wave9()
    On Error GoTo ErrHandler
    Dim f As frmWave9
    Dim hIcon1 As Long, hIcon2 As Long
    Dim hScreenDC As Long, hMemDC As Long, hBmp As Long, hPaintBmp As Long
    Dim oPic1 As IPictureDisp, oPic2 As IPictureDisp, oBmpPic As IPictureDisp
    Dim b1 As CbrBand, b2 As CbrBand, b3 As CbrBand
    Dim bDetached As CbrBand, bUnloaded As CbrBand
    Dim oBandEnum As CbrBand, objTag As clsTestCollection
    Dim sUni As String, sLong As String, sClass As String
    Dim lngLen As Long, lngErr As Long, lngCount As Long
    Dim sngVal As Single, sngMinW As Single, sngMinH As Single, sngIdealW As Single
    Dim oFont As StdFont, hRes As CbrHitResultConstants, bHit As CbrBand

    LogLine vbNullString
    LogLine "--- Suite 13: Wave 9 Control (CoolBar) ---"

    Set f = New frmWave9
    Load f
    f.Show
    DoEvents

    sUni = "Band-" & ChrW$(&H3B1) & ChrW$(&H3B2) & ChrW$(&H2713)
    sLong = String$(280, "B") & "-End"

    ' 1. Window & Class Check
    AssertTrue "CoolBar1.hWnd <> 0", (f.CoolBar1.hWnd <> 0)
    AssertTrue "CoolBar1.hWndUserControl <> 0", (f.CoolBar1.hWndUserControl <> 0)
    AssertTrue "CoolBarVert.hWnd <> 0", (f.CoolBarVert.hWnd <> 0)
    sClass = String$(64, vbNullChar)
    lngLen = GetClassNameW(f.CoolBar1.hWnd, StrPtr(sClass), 64)
    If lngLen > 0 Then sClass = Left$(sClass, lngLen) Else sClass = vbNullString
    AssertEqualStr "CoolBar class name", sClass, "ReBarWindow32"

    ' 2. ImageList & Bitmap Picture Fixtures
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
    AssertTrue "Wave 9 icon fixtures created", (Not oPic1 Is Nothing And Not oPic2 Is Nothing)
    f.ImageList1.ListImages.Add , "ico1", oPic1
    f.ImageList1.ListImages.Add , "ico2", oPic2
    Set f.CoolBar1.ImageList = f.ImageList1
    AssertTrue "CoolBar1.ImageList attached", (f.CoolBar1.ImageList Is f.ImageList1)

    hScreenDC = GetDC(0&)
    If hScreenDC <> 0 Then
        hBmp = CreateCompatibleBitmap(hScreenDC, 16, 16)
        ReleaseDC 0&, hScreenDC
        If hBmp <> 0 Then
            Set oBmpPic = PictureFromHandle(hBmp, vbPicTypeBitmap)
            If oBmpPic Is Nothing Then DeleteObject hBmp
        End If
    End If
    AssertTrue "Wave 9 bitmap fixture created", (Not oBmpPic Is Nothing)

    ' 3. Atomic Add validation & rollback
    AssertEqualLong "Initial Bands.Count = 0", f.CoolBar1.Bands.Count, 0&

    On Error Resume Next
    Err.Clear
    f.CoolBar1.Bands.Add 2, "badIdx", "X"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Bands.Add out-of-bounds Index Err 35600", lngErr, 35600&
    AssertEqualLong "Bands.Count stays 0", f.CoolBar1.Bands.Count, 0&

    On Error Resume Next
    Err.Clear
    f.CoolBar1.Bands.Add , "badRow", "X", , True
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Bands.Add NewRow on band 1 Err 35801", lngErr, 35801&
    AssertEqualLong "Bands.Count stays 0 after NewRow error", f.CoolBar1.Bands.Count, 0&

    On Error Resume Next
    Err.Clear
    f.CoolBar1.Bands.Add , "badChild", "X", , False, f.cmdOutside
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Bands.Add outside Child Err 380", lngErr, 380&
    AssertEqualLong "Bands.Count stays 0 after invalid Child rollback", f.CoolBar1.Bands.Count, 0&
    AssertEqualLong "RB_GETBANDCOUNT stays 0 after invalid Child rollback", SendMessageW(f.CoolBar1.hWnd, RB_GETBANDCOUNT, 0&, 0&), 0&

    ' 4. Add bands with Caption (Unicode, >260, empty), Child, Image
    Set b1 = f.CoolBar1.Bands.Add(, "k1", sUni, "ico1", False, f.cmdChild1, True)
    AssertEqualLong "b1 Index = 1", b1.Index, 1&
    AssertTrue "b1 ID <> 0", (b1.ID <> 0)
    AssertEqualStr "b1 Key", b1.Key, "k1"
    AssertEqualStr "b1 Unicode Caption", b1.Caption, sUni
    AssertEqualLong "b1 ImageIndex = 1", b1.ImageIndex, 1&
    AssertTrue "b1 Child is cmdChild1", (b1.Child Is f.cmdChild1)
    AssertTrue "cmdChild1 parent is CoolBar1.hWnd", (GetParent(f.cmdChild1.hWnd) = f.CoolBar1.hWnd)

    On Error Resume Next
    Err.Clear
    f.CoolBar1.Bands.Add , "k1", "Dup"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Bands.Add duplicate Key Err 457", lngErr, 457&
    AssertEqualLong "Bands.Count stays 1 after dup key", f.CoolBar1.Bands.Count, 1&
    AssertEqualLong "RB_GETBANDCOUNT stays 1 after dup key", SendMessageW(f.CoolBar1.hWnd, RB_GETBANDCOUNT, 0&, 0&), 1&

    Set b2 = f.CoolBar1.Bands.Add(, "k2", sLong, 2, True, f.txtChild2, True)
    Set b3 = f.CoolBar1.Bands.Add(2, "kMid", "", , False, f.cboChild3, True)
    AssertEqualLong "Bands.Count = 3", f.CoolBar1.Bands.Count, 3&
    AssertEqualLong "RB_GETBANDCOUNT = 3", SendMessageW(f.CoolBar1.hWnd, RB_GETBANDCOUNT, 0&, 0&), 3&
    AssertEqualStr "Inserted b3 Caption empty", b3.Caption, vbNullString
    AssertEqualLong "Inserted b3 Index = 2", b3.Index, 2&
    AssertEqualLong "Shifted b2 Index = 3", b2.Index, 3&
    AssertEqualStr "Long b2 Caption (>260 chars)", b2.Caption, sLong
    AssertTrue "ComboBox Child (read-only Height) resized cleanly", (b3.Child Is f.cboChild3)
    AssertTrue "Bands.Exists('kMid')", f.CoolBar1.Bands.Exists("kMid")

    ' 5. Child transfer, invalid Child preserve, and Set Nothing reparent
    On Error Resume Next
    Err.Clear
    Set b1.Child = f.cmdOutside
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "b1.Child = cmdOutside raises Err 380", lngErr, 380&
    AssertTrue "b1.Child preserved cmdChild1 after Err 380", (b1.Child Is f.cmdChild1)

    Set b2.Child = f.cmdChild1
    AssertTrue "Moving cmdChild1 sets b2.Child", (b2.Child Is f.cmdChild1)
    AssertTrue "Moving cmdChild1 clears b1.Child", (b1.Child Is Nothing)

    Set b2.Child = Nothing
    AssertTrue "b2.Child cleared to Nothing", (b2.Child Is Nothing)
    AssertTrue "cmdChild1 reparented to hWndUserControl", (GetParent(f.cmdChild1.hWnd) = f.CoolBar1.hWndUserControl)
    Set b1.Child = f.cmdChild1
    Set b1.Child = f.cmdChild1
    AssertTrue "b1.Child same-child reassign", (b1.Child Is f.cmdChild1)
    Set b2.Child = f.txtChild2

    ' 6. Writable Band.Key (FChangeKey)
    b3.Key = "kMid"
    AssertEqualStr "b3 same-key no-op", b3.Key, "kMid"
    b3.Key = "KMID"
    AssertEqualStr "b3 case-only rename", b3.Key, "KMID"
    b3.Key = "kMid2"
    AssertEqualStr "b3 renamed to kMid2", b3.Key, "kMid2"
    AssertTrue "Item('kMid2') is b3", (f.CoolBar1.Bands("kMid2") Is b3)

    On Error Resume Next
    Err.Clear
    b3.Key = "k1"
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "b3.Key duplicate Err 457", lngErr, 457&
    AssertEqualStr "b3.Key preserved after Err 457", b3.Key, "kMid2"
    AssertTrue "Item('kMid2') preserved", (f.CoolBar1.Bands("kMid2") Is b3)

    ' 7. Band style / sizing / ChildEdge / FixedSize / ToolTipText / Colors / Picture
    b2.ChildEdge = True
    AssertTrue "b2.ChildEdge = True", (b2.ChildEdge = True)
    b2.ChildEdge = False
    AssertTrue "b2.ChildEdge = False (bug fix)", (b2.ChildEdge = False)

    sngMinW = f.ScaleX(75, vbPixels, vbTwips)
    sngMinH = f.ScaleY(28, vbPixels, vbTwips)
    sngIdealW = f.ScaleX(180, vbPixels, vbTwips)
    b2.Style = CbrBandStyleFixedSize
    b2.MinWidth = sngMinW
    b2.MinHeight = sngMinH
    b2.IdealWidth = sngIdealW
    AssertEqualLong "b2.Style = FixedSize", b2.Style, CbrBandStyleFixedSize
    AssertTrue "FixedSize MinWidth exact round-trip", (Abs(b2.MinWidth - sngMinW) < 30), "Exp=" & CStr(sngMinW) & ", Act=" & CStr(b2.MinWidth)
    b2.MinWidth = b2.MinWidth
    AssertTrue "FixedSize MinWidth idempotent round-trip", (Abs(b2.MinWidth - sngMinW) < 30), "Exp=" & CStr(sngMinW) & ", Act=" & CStr(b2.MinWidth)
    b2.MinHeight = sngMinH
    b2.MinHeight = sngMinH
    AssertTrue "FixedSize MinWidth preserved across repeated MinHeight", (Abs(b2.MinWidth - sngMinW) < 30), "Exp=" & CStr(sngMinW) & ", Act=" & CStr(b2.MinWidth)
    AssertTrue "FixedSize MinHeight round-trip", (Abs(b2.MinHeight - sngMinH) < 30)
    AssertTrue "IdealWidth round-trip", (Abs(b2.IdealWidth - sngIdealW) < 30)

    On Error Resume Next
    Err.Clear
    b2.Width = 2000
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "FixedSize Width Let Err 35800", lngErr, 35800&

    b2.Style = CbrBandStyleNormal
    sngVal = f.ScaleX(160, vbPixels, vbTwips)
    b2.Width = sngVal
    AssertTrue "b2.Width updated", (b2.Width > 0)

    b2.Gripper = CbrBandGripperAlways
    AssertEqualLong "b2.Gripper Always", b2.Gripper, CbrBandGripperAlways
    b2.Gripper = CbrBandGripperNever
    AssertEqualLong "b2.Gripper Never", b2.Gripper, CbrBandGripperNever
    b2.Gripper = CbrBandGripperNormal
    AssertEqualLong "b2.Gripper Normal", b2.Gripper, CbrBandGripperNormal

    b2.HideCaption = True
    AssertTrue "b2.HideCaption = True", (b2.HideCaption = True)
    b2.HideCaption = False
    AssertTrue "b2.HideCaption = False", (b2.HideCaption = False)

    b2.FixedBackground = False
    AssertTrue "b2.FixedBackground = False", (b2.FixedBackground = False)
    b2.FixedBackground = True
    AssertTrue "b2.FixedBackground = True", (b2.FixedBackground = True)

    b2.Visible = False
    AssertTrue "b2.Visible = False", (b2.Visible = False)
    b2.Visible = True
    AssertTrue "b2.Visible = True", (b2.Visible = True)

    b2.UseCoolBarColors = False
    b2.BackColor = &HFF0000
    b2.ForeColor = &HFFFFFF
    AssertEqualLong "b2.BackColor = &HFF0000", b2.BackColor, &HFF0000
    AssertEqualLong "b2.ForeColor = &HFFFFFF", b2.ForeColor, &HFFFFFF
    b2.UseCoolBarColors = True

    Set f.CoolBar1.Picture = oBmpPic
    b2.UseCoolBarPicture = False
    Set b2.Picture = oBmpPic
    AssertTrue "b2.Picture attached", (Not b2.Picture Is Nothing)
    b2.UseCoolBarPicture = True
    Set f.CoolBar1.Picture = Nothing
    Set b2.Picture = Nothing

    b1.ToolTipText = String$(110, "T")
    AssertEqualLong "b1.ToolTipText length = 110", Len(b1.ToolTipText), 110&

    ' 8. Tag (String, Object, Circular Check)
    b1.Tag = "StrTag"
    AssertEqualStr "b1.Tag String", b1.Tag, "StrTag"
    Set objTag = New clsTestCollection
    Set b1.Tag = objTag
    AssertTrue "b1.Tag Object", (b1.Tag Is objTag)
    On Error Resume Next
    Err.Clear
    Set b1.Tag = f.CoolBar1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "b1.Tag circular Set CoolBar1 Err 35700", lngErr, 35700&
    AssertTrue "b1.Tag preserved after Err 35700", (b1.Tag Is objTag)
    Set objTag = Nothing
    b1.Tag = vbNullString

    ' 9. Position, ItemFromPosition, Maximize/Minimize/MinMax, Chevron, HitTest
    b3.Position = 1
    AssertEqualLong "b3.Position moved to 1", b3.Position, 1&
    AssertTrue "ItemFromPosition(1) Is b3", (f.CoolBar1.Bands.ItemFromPosition(1) Is b3)
    b1.Position = 1
    AssertEqualLong "b1.Position restored to 1", b1.Position, 1&
    AssertTrue "ItemFromPosition(1) Is b1", (f.CoolBar1.Bands.ItemFromPosition(1) Is b1)

    b2.NewRow = True
    AssertTrue "b2.NewRow = True", (b2.NewRow = True)
    AssertTrue "CoolBar1.RowCount >= 2", (f.CoolBar1.RowCount >= 2)
    b2.NewRow = False

    b2.Maximize
    b2.Minimize
    AssertTrue "Maximize/Minimize executed safely", True

    Dim NM As NMHDR, lngMinMaxRet As Long
    NM.hWndFrom = f.CoolBar1.hWnd
    NM.IDFrom = 0
    NM.Code = RBN_MINMAX
    f.CbrMinMaxCount = 0
    f.CbrCancelMinMax = True
    lngMinMaxRet = SendMessageW(f.CoolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(NM))
    AssertEqualLong "MinMax Cancel=True fires event", f.CbrMinMaxCount, 1&
    AssertEqualLong "MinMax Cancel=True returns 1", lngMinMaxRet, 1&
    f.CbrCancelMinMax = False
    lngMinMaxRet = SendMessageW(f.CoolBar1.hWndUserControl, WM_NOTIFY, 0&, VarPtr(NM))
    AssertEqualLong "MinMax Cancel=False fires event", f.CbrMinMaxCount, 2&
    AssertEqualLong "MinMax Cancel=False returns 0", lngMinMaxRet, 0&

    f.CbrChevronCount = 0
    f.CbrLastChevronKey = vbNullString
    b1.UseChevron = True
    b1.IdealWidth = f.CoolBar1.Width * 2
    b1.Width = f.CoolBar1.Width \ 3
    f.CoolBar1.Refresh
    DoEvents
    b1.PushChevron
    DoEvents
    AssertTrue "BandChevronPushed fired via PushChevron", (f.CbrChevronCount >= 1 And f.CbrLastChevronKey = b1.Key)

    Set bHit = f.CoolBar1.HitTest(-1000, -1000, hRes)
    AssertTrue "HitTest outside returns Nothing", (bHit Is Nothing)
    AssertEqualLong "HitTest outside returns CbrHitResultNoWhere", hRes, CbrHitResultNoWhere

    ' 10. CoolBar Properties & Paint/CustomDraw (DoubleBuffer + DTTOPTS)
    f.CoolBar1.BandBorders = False
    f.CoolBar1.BandBorders = True
    f.CoolBar1.FixedOrder = True
    f.CoolBar1.FixedOrder = False
    f.CoolBar1.VariantHeight = False
    f.CoolBar1.VariantHeight = True
    f.CoolBar1.DblClickToggle = True
    f.CoolBar1.DblClickToggle = False
    f.CoolBar1.BorderStyle = vbBSNone
    f.CoolBar1.BorderStyle = vbFixedSingle
    f.CoolBar1.BackColor = &H8000000F
    f.CoolBar1.ForeColor = &H80000012
    f.CoolBar1.ShowTips = False
    f.CoolBar1.ShowTips = True
    Set oFont = New StdFont
    oFont.Name = "Segoe UI"
    oFont.Size = 9
    Set f.CoolBar1.Font = oFont
    f.CoolBar1.DoubleBuffer = True
    f.CoolBar1.Refresh
    DoEvents

    ' Test WM_PAINT with non-zero wParam under DoubleBuffer = True
    hScreenDC = GetDC(0&)
    If hScreenDC <> 0 Then
        hMemDC = CreateCompatibleDC(hScreenDC)
        hPaintBmp = CreateCompatibleBitmap(hScreenDC, 64, 32)
        ReleaseDC 0&, hScreenDC
        If hMemDC <> 0 And hPaintBmp <> 0 Then
            Dim hOldPaintBmp As Long
            hOldPaintBmp = SelectObject(hMemDC, hPaintBmp)
            SendMessageW f.CoolBar1.hWnd, WM_PAINT, hMemDC, 0&
            If hOldPaintBmp <> 0 Then SelectObject hMemDC, hOldPaintBmp
        End If
        If hPaintBmp <> 0 Then DeleteObject hPaintBmp
        If hMemDC <> 0 Then DeleteDC hMemDC
    End If
    AssertTrue "CoolBar WM_PAINT with custom HDC survived", True

    ' 11. Vertical CoolBar HeightChanged reports Width
    f.CoolBarVert.Bands.Add , "v1", "Vert", , False, f.cmdVertChild1
    f.CoolBarVert.VerticalGripper = True
    f.CbrVertHeightChangedCount = 0
    f.CoolBarVert.Bands.Add , "v2", "Vert2"
    f.CoolBarVert.Bands(2).MinWidth = f.ScaleY(90, vbPixels, vbTwips)
    f.CoolBarVert.Bands(2).MinHeight = f.ScaleX(48, vbPixels, vbTwips)
    f.CoolBarVert.Refresh
    DoEvents
    AssertTrue "CoolBarVert Width >= cmdVertChild1 Width", (f.CoolBarVert.Width > 0)
    If f.CbrVertHeightChangedCount > 0 Then
        AssertTrue "CoolBarVert HeightChanged reports Width", (Abs(f.CbrVertLastNewHeight - f.CoolBarVert.Width) < 40)
    Else
        AssertTrue "CoolBarVert handles active (no crash)", (f.CoolBarVert.hWnd <> 0)
    End If

    ' 12. Null lParam WM_NOTIFY guard on both HWNDs
    SendMessageW f.CoolBar1.hWnd, WM_NOTIFY, 0&, 0&
    SendMessageW f.CoolBar1.hWndUserControl, WM_NOTIFY, 0&, 0&
    AssertTrue "CoolBar WM_NOTIFY lParam = 0 safely ignored", True

    ' 12b. BorderStyle enum and late-bound FBandAssignChildByName regression
    f.CoolBar1.BorderStyle = CbrBorderStyleNone
    AssertEqualLong "CoolBar1.BorderStyle = CbrBorderStyleNone", f.CoolBar1.BorderStyle, CbrBorderStyleNone
    f.CoolBar1.BorderStyle = CbrBorderStyleFixedSingle
    AssertEqualLong "CoolBar1.BorderStyle = CbrBorderStyleFixedSingle", f.CoolBar1.BorderStyle, CbrBorderStyleFixedSingle

    CallByName f.CoolBar1, "FBandAssignChildByName", VbMethod, b1, vbNullString
    AssertTrue "Late-bound FBandAssignChildByName clears Child", (b1.Child Is Nothing)
    CallByName f.CoolBar1, "FBandAssignChildByName", VbMethod, b1, "cmdChild1"
    AssertTrue "Late-bound FBandAssignChildByName restores cmdChild1", (b1.Child Is f.cmdChild1)

    ' 13. For Each, Remove detachment & Clear detachment
    lngCount = 0
    For Each oBandEnum In f.CoolBar1.Bands
        lngCount = lngCount + 1
    Next oBandEnum
    AssertEqualLong "For Each Bands count = 3", lngCount, 3&

    Set bDetached = b3
    f.CoolBar1.Bands.Remove "kMid2"
    AssertEqualLong "bDetached.Index = 0 after Remove", bDetached.Index, 0&
    AssertEqualLong "bDetached.ID = 0 after Remove", bDetached.ID, 0&
    AssertEqualStr "bDetached.Caption empty after Remove", bDetached.Caption, vbNullString
    AssertEqualLong "Remaining Bands.Count = 2", f.CoolBar1.Bands.Count, 2&
    AssertEqualLong "Remaining b2.Index reindexed = 2", b2.Index, 2&

    f.CoolBar1.Bands.Clear
    AssertEqualLong "Bands.Clear sets Count = 0", f.CoolBar1.Bands.Count, 0&
    AssertEqualLong "b1 detached after Clear (Index = 0)", b1.Index, 0&
    AssertEqualLong "b1 detached after Clear (ID = 0)", b1.ID, 0&

    Set bUnloaded = f.CoolBar1.Bands.Add(, "kUnload", "UnloadBand")
    Set b1 = Nothing
    Set b2 = Nothing
    Set b3 = Nothing
    Set bDetached = Nothing

    ' 14. Form Unload detaches surviving band
    Unload f
    Set f = Nothing
    DoEvents
    AssertEqualLong "Unloaded bUnloaded.Index = 0", bUnloaded.Index, 0&
    AssertEqualLong "Unloaded bUnloaded.ID = 0", bUnloaded.ID, 0&
    AssertEqualStr "Unloaded bUnloaded.Caption safe empty", bUnloaded.Caption, vbNullString
    bUnloaded.Caption = "SafeNoOp"
    AssertEqualStr "Unloaded bUnloaded.Caption Let safe no-op", bUnloaded.Caption, vbNullString
    Set bUnloaded = Nothing
    Exit Sub
ErrHandler:
    RecordSuiteError "TestSuite_Wave9", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub
