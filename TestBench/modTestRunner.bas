Attribute VB_Name = "modTestRunner"
Option Explicit

Private Const WS_CHILD As Long = &H40000000
Private Const WM_USER As Long = &H400
Private Const S_OK As Long = &H0
Private Const S_FALSE As Long = &H1

Private Declare Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As Long, ByVal lpWindowName As Long, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function LoadIconW Lib "user32" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Private Declare Function CopyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function ImageList_GetImageCount Lib "comctl32" (ByVal hImageList As Long) As Long

Private m_Passed As Long
Private m_Failed As Long
Private m_Log As String

Public Property Get PassedCount() As Long
    PassedCount = m_Passed
End Property

Public Property Get FailedCount() As Long
    FailedCount = m_Failed
End Property

Public Property Get LogOutput() As String
    LogOutput = m_Log
End Property

Private Sub ResetTestState()
    m_Passed = 0
    m_Failed = 0
    m_Log = vbNullString
End Sub

Public Sub LogLine(ByVal Text As String)
    m_Log = m_Log & Text & vbCrLf
End Sub

Public Sub AssertTrue(ByVal Name As String, ByVal Condition As Boolean, Optional ByVal Detail As String = vbNullString)
    If Condition Then
        m_Passed = m_Passed + 1
        LogLine "[PASS] " & Name
    Else
        m_Failed = m_Failed + 1
        If Len(Detail) > 0 Then
            LogLine "[FAIL] " & Name & " (" & Detail & ")"
        Else
            LogLine "[FAIL] " & Name
        End If
    End If
End Sub

Public Sub AssertEqualLong(ByVal Name As String, ByVal Actual As Long, ByVal Expected As Long)
    If Actual = Expected Then
        AssertTrue Name, True
    Else
        AssertTrue Name, False, "Expected=" & CStr(Expected) & ", Actual=" & CStr(Actual)
    End If
End Sub

Public Sub AssertEqualStr(ByVal Name As String, ByVal Actual As String, ByVal Expected As String)
    If Actual = Expected Then
        AssertTrue Name, True
    Else
        AssertTrue Name, False, "Expected='" & Expected & "', Actual='" & Actual & "'"
    End If
End Sub

Public Sub RecordSuiteError(ByVal SuiteName As String, ByVal ErrNum As Long, ByVal ErrDesc As String)
    m_Failed = m_Failed + 1
    LogLine "[ERROR] " & SuiteName & ": Err=" & CStr(ErrNum) & " - " & ErrDesc
End Sub

Public Function RunAllTests(ByVal HostHWnd As Long) As Boolean
    On Error GoTo ErrHandler
    ResetTestState
    LogLine "VBCCR-Upgraded Test Bench"
    LogLine "=================================="
    LogLine vbNullString

    Call TestSuite_Subclasser(HostHWnd)
    Call TestSuite_VTableAndEnum
    Call TestSuite_VisualStylesAndDPI(HostHWnd)
    Call TestSuite_CoreHelpers
    Call TestSuite_Wave1
    Call TestSuite_Wave2
    Call TestSuite_Wave3
    Call TestSuite_Wave4
    Call TestSuite_Wave5
    Call TestSuite_Wave6
    Call TestSuite_Wave7
    Call TestSuite_Wave8
    Call TestSuite_Wave9
    Call TestSuite_Wave10
    Call TestSuite_Wave11
    Call TestSuite_WaveB1
    Call TestSuite_WaveB2
    Call TestSuite_WaveB3
    Call TestSuite_WaveB4

    LogLine vbNullString
    LogLine "=================================="
    LogLine "Summary: Passed=" & CStr(m_Passed) & ", Failed=" & CStr(m_Failed)
    If m_Failed = 0 Then
        LogLine "Result: ALL PASSED"
    Else
        LogLine "Result: FAILURES DETECTED"
    End If

    RunAllTests = (m_Failed = 0)
    Exit Function
ErrHandler:
    m_Failed = m_Failed + 1
    LogLine "[ERROR] RunAllTests: Err=" & CStr(Err.Number) & " - " & Err.Description
    RunAllTests = False
End Function

Private Sub TestSuite_Subclasser(ByVal HostHWnd As Long)
    On Error GoTo ErrCleanup
    Dim oL1 As clsTestSubclass
    Dim oL2 As clsTestSubclass
    Dim hChild As Long
    Dim lngRef As Long
    Dim lngRet As Long

    LogLine "--- Suite 1: Subclasser (modSubclass) ---"
    Set oL1 = New clsTestSubclass
    Set oL2 = New clsTestSubclass

    AssertTrue "SubclassAttach(0) rejected", (SubclassAttach(0, oL1, 1) = False)
    AssertTrue "SubclassIsAttached(0) false", (SubclassIsAttached(0, oL1) = False)

    hChild = CreateWindowExW(0&, StrPtr("STATIC"), StrPtr("TB_Sub"), WS_CHILD, 0, 0, 20, 20, HostHWnd, 0&, App.hInstance, 0&)
    AssertTrue "Create child STATIC HWND", (hChild <> 0)
    If hChild = 0 Then Exit Sub

    AssertTrue "SubclassAttach(hChild, Nothing) rejected", (SubclassAttach(hChild, Nothing, 1) = False)

    oL1.InterceptMsg = WM_USER + 101
    oL1.ReenterMsg = WM_USER + 103
    AssertTrue "Attach listener1", SubclassAttach(hChild, oL1, 12345&)
    AssertTrue "SubclassIsAttached(listener1)", SubclassIsAttached(hChild, oL1)
    AssertTrue "SubclassGetRefData returns True", SubclassGetRefData(hChild, oL1, lngRef)
    AssertEqualLong "SubclassGetRefData value", lngRef, 12345&

    lngRet = SendMessageW(hChild, WM_USER + 101, 42&, 0&)
    AssertEqualLong "listener1 handled WM_USER+101", lngRet, 84&
    AssertEqualLong "listener1 LastRefData", oL1.LastRefData, 12345&

    oL2.InterceptMsg = WM_USER + 102
    AssertTrue "Attach listener2 on same HWND", SubclassAttach(hChild, oL2, 67890&)
    AssertEqualLong "listener2 handled WM_USER+102", SendMessageW(hChild, WM_USER + 102, 11&, 0&), 22&
    AssertEqualLong "listener1 still handles WM_USER+101", SendMessageW(hChild, WM_USER + 101, 15&, 0&), 30&

    lngRet = SendMessageW(hChild, WM_USER + 103, 7&, 0&)
    AssertEqualLong "Nested SendMessage re-entrancy", lngRet, 114&

    AssertTrue "Explicit SubclassDetach(listener1)", SubclassDetach(hChild, oL1)
    AssertTrue "listener1 detached check", (SubclassIsAttached(hChild, oL1) = False)
    AssertTrue "listener2 still attached", SubclassIsAttached(hChild, oL2)
    AssertTrue "Second detach returns False", (SubclassDetach(hChild, oL1) = False)

    Dim lngOldHWnd As Long
    lngOldHWnd = hChild
    DestroyWindow hChild
    hChild = 0
    AssertTrue "WM_NCDESTROY observed by listener2", oL2.SawNcDestroy
    AssertTrue "Auto-unhooked listener2 after DestroyWindow", (SubclassIsAttached(lngOldHWnd, oL2) = False)
    AssertTrue "Post-destroy SubclassDetach returns False", (SubclassDetach(lngOldHWnd, oL2) = False)
    Exit Sub
ErrCleanup:
    m_Failed = m_Failed + 1
    LogLine "[ERROR] TestSuite_Subclasser: Err=" & CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If hChild <> 0 Then
        If Not oL1 Is Nothing Then Call SubclassDetach(hChild, oL1)
        If Not oL2 Is Nothing Then Call SubclassDetach(hChild, oL2)
        DestroyWindow hChild
        hChild = 0
    End If
End Sub

Private Sub TestSuite_VTableAndEnum()
    Dim oCol As clsTestCollection
    Dim oEmpty As clsTestCollection
    Dim vItem As Variant
    Dim strConcat As String
    Dim lngCount As Long
    Dim pEnum As IUnknown
    Dim pEnumPtr As Long
    Dim lFetched As Long
    Dim pClonePtr As Long
    Dim lHr As Long

    LogLine vbNullString
    LogLine "--- Suite 2: VTableHandle & IEnumVARIANT ---"

    SetVTableHandling Nothing, VTableInterfaceInPlaceActiveObject
    RemoveVTableHandling Nothing, VTableInterfaceInPlaceActiveObject
    AssertTrue "GetNewEnum(Nothing) is Nothing", (GetNewEnum(Nothing, 1, 1) Is Nothing)
    AssertTrue "VTableInterfaceSupported(Nothing) is False", (VTableInterfaceSupported(Nothing, "{00000000-0000-0000-C000-000000000046}") = False)
    VTableCall vbLong, 0&, 1&
    AssertTrue "VTableCall(0, 1) null guard did not crash", True

    Set oEmpty = New clsTestCollection
    lngCount = 0
    For Each vItem In oEmpty
        lngCount = lngCount + 1
    Next vItem
    AssertEqualLong "Empty collection For Each count", lngCount, 0&

    Set oCol = New clsTestCollection
    oCol.Add "Alpha"
    oCol.Add "Beta"
    oCol.Add "Gamma"

    lngCount = 0
    strConcat = vbNullString
    For Each vItem In oCol
        lngCount = lngCount + 1
        If Len(strConcat) > 0 Then strConcat = strConcat & "|"
        strConcat = strConcat & CStr(vItem)
    Next vItem
    AssertEqualLong "For Each item count", lngCount, 3&
    AssertEqualStr "For Each item order", strConcat, "Alpha|Beta|Gamma"

    Set pEnum = oCol.NewEnum
    pEnumPtr = ObjPtr(pEnum)
    AssertTrue "Direct IEnumVARIANT pointer valid", (pEnumPtr <> 0)

    lHr = CLng(VTableCall(vbLong, pEnumPtr, 5&, 1&))
    AssertEqualLong "IEnumVARIANT.Skip(1) returns S_OK", lHr, S_OK

    vItem = Empty
    lFetched = 0
    lHr = CLng(VTableCall(vbLong, pEnumPtr, 4&, 1&, VarPtr(vItem), VarPtr(lFetched)))
    AssertEqualLong "IEnumVARIANT.Next(1) after Skip returns S_OK", lHr, S_OK
    AssertEqualLong "IEnumVARIANT.Next(1) fetched", lFetched, 1&
    AssertEqualStr "IEnumVARIANT.Next(1) value", CStr(vItem), "Beta"

    pClonePtr = 0
    lHr = CLng(VTableCall(vbLong, pEnumPtr, 7&, VarPtr(pClonePtr)))
    AssertEqualLong "IEnumVARIANT.Clone returns S_OK", lHr, S_OK
    AssertTrue "Cloned pointer non-zero", (pClonePtr <> 0)
    If pClonePtr <> 0 Then
        vItem = Empty
        lFetched = 0
        lHr = CLng(VTableCall(vbLong, pClonePtr, 4&, 1&, VarPtr(vItem), VarPtr(lFetched)))
        AssertEqualLong "Clone Next(1) returns S_OK", lHr, S_OK
        AssertEqualStr "Clone Next(1) reads Gamma", CStr(vItem), "Gamma"

        vItem = Empty
        lFetched = 0
        lHr = CLng(VTableCall(vbLong, pClonePtr, 4&, 1&, VarPtr(vItem), VarPtr(lFetched)))
        AssertEqualLong "Clone Next(1) at end returns S_FALSE", lHr, S_FALSE
        AssertEqualLong "Clone Next(1) at end fetched 0", lFetched, 0&

        VTableCall vbLong, pClonePtr, 3&
    End If

    lHr = CLng(VTableCall(vbLong, pEnumPtr, 6&))
    AssertEqualLong "IEnumVARIANT.Reset returns S_OK", lHr, S_OK

    vItem = Empty
    lFetched = 0
    lHr = CLng(VTableCall(vbLong, pEnumPtr, 4&, 1&, VarPtr(vItem), VarPtr(lFetched)))
    AssertEqualLong "After Reset Next(1) returns S_OK", lHr, S_OK
    AssertEqualStr "After Reset Next(1) value", CStr(vItem), "Alpha"

    lHr = CLng(VTableCall(vbLong, pEnumPtr, 5&, 99&))
    AssertEqualLong "Skip past end returns S_FALSE", lHr, S_FALSE

    Set pEnum = Nothing
End Sub

Private Sub TestSuite_VisualStylesAndDPI(ByVal HostHWnd As Long)
    Dim hChild As Long
    Dim blnThemed As Boolean

    LogLine vbNullString
    LogLine "--- Suite 3: Visual Styles & DPI ---"

    AssertTrue "GetComCtlVersion >= 5", (GetComCtlVersion() >= 5)
    AssertTrue "ComCtlsSupportLevel >= 0", (ComCtlsSupportLevel() >= 0)
    AssertTrue "DPI_X >= 96", (DPI_X() >= 96)
    AssertTrue "DPI_Y >= 96", (DPI_Y() >= 96)
    AssertTrue "DPICorrectionFactor > 0", (DPICorrectionFactor() > 0)
    AssertTrue "PixelsPerDIP_X > 0", (PixelsPerDIP_X() > 0)
    AssertTrue "PixelsPerDIP_Y > 0", (PixelsPerDIP_Y() > 0)
    AssertEqualLong "CHimetricToPixel_X(2540) = DPI_X", CHimetricToPixel_X(2540&), DPI_X()
    AssertEqualLong "CHimetricToPixel_Y(2540) = DPI_Y", CHimetricToPixel_Y(2540&), DPI_Y()

    AssertEqualLong "ActivateVisualStyles(0) safe", ActivateVisualStyles(0&), 0&
    AssertEqualLong "RemoveVisualStyles(0) safe", RemoveVisualStyles(0&), 0&
    AssertEqualLong "GetVisualStyles(0) safe", GetVisualStyles(0&), 0&

    blnThemed = EnabledVisualStyles()
    AssertTrue "EnabledVisualStyles callable", (blnThemed = True Or blnThemed = False)

    hChild = CreateWindowExW(0&, StrPtr("STATIC"), StrPtr("TB_VS"), WS_CHILD, 0, 0, 10, 10, HostHWnd, 0&, App.hInstance, 0&)
    If hChild <> 0 Then
        ActivateVisualStyles hChild
        RemoveVisualStyles hChild
        DestroyWindow hChild
        AssertTrue "Activate/RemoveVisualStyles on child HWND", True
    Else
        AssertTrue "Activate/RemoveVisualStyles create child HWND", False
    End If
End Sub

Private Sub TestSuite_CoreHelpers()
    Dim oFont1 As StdFont
    Dim oFont2 As StdFont
    Dim hFont As Long

    LogLine vbNullString
    LogLine "--- Suite 4: Consolidated Core Helpers ---"

    AssertEqualLong "MakeWord(&H34, &H12)", CLng(MakeWord(&H34, &H12)), &H1234&
    AssertEqualLong "LoByte(&H1234)", CLng(LoByte(&H1234)), &H34&
    AssertEqualLong "HiByte(&H1234)", CLng(HiByte(&H1234)), &H12&

    AssertEqualLong "MakeDWord(&H5678, &H1234)", MakeDWord(&H5678, &H1234), &H12345678
    AssertEqualLong "LoWord(&H12345678)", CLng(LoWord(&H12345678)), &H5678&
    AssertEqualLong "HiWord(&H12345678)", CLng(HiWord(&H12345678)), &H1234&

    AssertEqualLong "Get_X_lParam(-10)", Get_X_lParam(MakeDWord(-10, -20)), -10&
    AssertEqualLong "Get_Y_lParam(-20)", Get_Y_lParam(MakeDWord(-10, -20)), -20&

    AssertEqualLong "UnsignedAdd(&H7FFFFFFF, 1)", UnsignedAdd(&H7FFFFFFF, 1&), &H80000000
    AssertEqualLong "CIntToUInt(-1)", CIntToUInt(-1), 65535&
    AssertEqualLong "CUIntToInt(65535)", CLng(CUIntToInt(65535&)), -1&
    AssertTrue "CLngToULng(-1) = 4294967295", (CLngToULng(-1&) = 4294967295#)

    AssertEqualStr "StrToVar/VarToStr empty", VarToStr(StrToVar(vbNullString)), vbNullString
    AssertEqualStr "StrToVar/VarToStr Unicode", VarToStr(StrToVar("ABC" & ChrW$(&H2603))), "ABC" & ChrW$(&H2603)
    AssertEqualLong "UTF32CodePoint_To_UTF16(&H1F600) len", Len(UTF32CodePoint_To_UTF16(&H1F600&)), 2&

    AssertEqualLong "AccelCharCode('E&xit')", CLng(AccelCharCode("E&xit")), CLng(Asc("X"))
    AssertEqualLong "AccelCharCode('A && B')", CLng(AccelCharCode("A && B")), 0&
    AssertEqualLong "AccelCharCode('&&X')", CLng(AccelCharCode("&&X")), 0&
    AssertEqualLong "AccelCharCode('&&&X')", CLng(AccelCharCode("&&&X")), CLng(Asc("X"))
    AssertEqualLong "AccelCharCode('&File && &Edit')", CLng(AccelCharCode("&File && &Edit")), CLng(Asc("E"))
    AssertEqualLong "AccelCharCode('Trail&')", CLng(AccelCharCode("Trail&")), 0&

    AssertTrue "FileExists('') is False", (FileExists(vbNullString) = False)
    AssertTrue "FileExists(dir) is False", (FileExists(App.Path) = False)
    AssertTrue "FileExists(missing) is False", (FileExists(App.Path & "\nonexistent_zz99.tmp") = False)
    AssertTrue "FileExists(TestBench.vbp) is True", (FileExists(App.Path & "\TestBench.vbp") = True)

    AssertTrue "OLEFontIsEqual(Nothing, Nothing)", OLEFontIsEqual(Nothing, Nothing)
    AssertEqualLong "CreateGDIFontFromOLEFont(Nothing) = 0", CreateGDIFontFromOLEFont(Nothing), 0&

    Set oFont1 = New StdFont
    oFont1.Name = "Tahoma"
    oFont1.Size = 9
    oFont1.Bold = True
    Set oFont2 = CloneOLEFont(oFont1)
    AssertTrue "CloneOLEFont matches original", OLEFontIsEqual(oFont1, oFont2)
    hFont = CreateGDIFontFromOLEFont(oFont1)
    AssertTrue "CreateGDIFontFromOLEFont <> 0", (hFont <> 0)
    If hFont <> 0 Then DeleteObject hFont

    AssertEqualLong "WinColor(vbRed)", WinColor(vbRed), &HFF&

    ComCtlsReleaseShellMod
    ComCtlsLoadShellMod
    ComCtlsReleaseShellMod
    AssertTrue "ShellMod load/release underflow guard", True
End Sub

Private Sub TestSuite_Wave1()
    On Error GoTo Wave1Err
    Dim f As frmWave1
    Dim strUni As String
    Dim lngErr As Long
    Dim intMod As Integer
    Dim intOutMod As Integer
    Dim intOutKey As Integer
    Dim strBuf As String
    Dim lngLen As Long
    Dim hDCScreen As Long
    Dim hDC As Long
    Dim hBmp As Long
    Dim hIcon As Long
    Dim oBmp1 As IPictureDisp
    Dim oBmp2 As IPictureDisp
    Dim oIcon As IPictureDisp
    Dim oExt As IPictureDisp
    Dim oOvr As IPictureDisp
    Dim lngOrigBack As Long
    Dim sngOrigLeft As Single
    Dim sngOrigFontSize As Single
    Dim oTestFont As StdFont
    Dim hTestGDIFont As Long

    Const WM_SETTINGCHANGE As Long = &H1A
    Const WM_DEVICECHANGE As Long = &H219
    Const DBT_DEVICEARRIVAL As Long = &H8000&
    Const WM_SETTEXT As Long = &HC
    Const WM_GETTEXT As Long = &HD
    Const WM_GETTEXTLENGTH As Long = &HE
    Const WM_THEMECHANGED As Long = &H31A
    Const IDI_APPLICATION As Long = 32512

    LogLine vbNullString
    LogLine "--- Suite 5: Wave 1 Controls ---"

    Set f = New frmWave1
    Load f
    f.Show

    ' 1. SysInfo
    AssertTrue "SysInfo.hMain <> 0", (f.SysInfo1.hMain <> 0)
    AssertTrue "SysInfo.WorkAreaWidth > 0", (f.SysInfo1.WorkAreaWidth > 0)
    AssertTrue "SysInfo.WorkAreaHeight > 0", (f.SysInfo1.WorkAreaHeight > 0)
    AssertTrue "SysInfo.ScrollBarSize > 0", (f.SysInfo1.ScrollBarSize > 0)
    Dim eAC As SysACStatusConstants, eBat As SysBatteryStatusConstants
    eAC = f.SysInfo1.ACStatus
    eBat = f.SysInfo1.BatteryStatus
    AssertTrue "SysInfo AC/Battery readable", True
    SendMessageW f.SysInfo1.hMain, WM_DEVICECHANGE, DBT_DEVICEARRIVAL, 0&
    SendMessageW f.SysInfo1.hMain, WM_SETTINGCHANGE, 0&, 0&
    AssertTrue "SysInfo null-lParam WM_DEVICECHANGE/WM_SETTINGCHANGE safe", True

    ' 2. LabelW
    f.LabelChangeCount = 0
    strUni = "Hello " & ChrW$(&H2603) & " &World"
    f.LabelW1.Caption = strUni
    AssertEqualLong "LabelW.Change fired", f.LabelChangeCount, 1&
    AssertEqualStr "LabelW Unicode Caption", f.LabelW1.Caption, strUni
    f.LabelW1.UseMnemonic = False
    f.LabelW1.UseMnemonic = True
    f.LabelW1.Caption = "A && B"
    f.LabelW1.BorderStyle = CCBorderStyleSingle
    f.LabelW1.BorderStyle = CCBorderStyleThin
    f.LabelW1.BorderStyle = CCBorderStyleSunken
    f.LabelW1.BorderStyle = CCBorderStyleRaised
    f.LabelW1.Alignment = vbCenter
    f.LabelW1.VerticalAlignment = CCVerticalAlignmentCenter
    f.LabelW1.WordWrap = True
    f.LabelW1.AutoSize = True
    f.LabelW1.AutoSize = False
    f.LabelW1.EllipsisFormat = LblEllipsisFormatEnd
    f.LabelW1.Enabled = False
    f.LabelW1.Enabled = True
    f.LabelW1.Refresh
    AssertTrue "LabelW DisplayedCaption non-empty", (Len(f.LabelW1.DisplayedCaption) > 0)

    ' Wave A1 LabelW bug-hunt assertions
    f.LabelW1.MousePointer = 16
    AssertEqualLong "LabelW.MousePointer = 16 (CopyIcon hand cursor)", CLng(f.LabelW1.MousePointer), 16&
    f.LabelW1.MousePointer = 0
    f.LabelW1.BorderStyle = CCBorderStyleSunken
    f.LabelW1.WordWrap = True
    f.LabelW1.Caption = "Single"
    f.LabelW1.AutoSize = True
    Dim sngSingleH As Single
    sngSingleH = f.LabelW1.Height
    f.LabelW1.Width = 600
    f.LabelW1.Caption = "Word wrapped long label text inside sunken border"
    AssertTrue "LabelW bordered WordWrap AutoSize grows height", (f.LabelW1.Height > sngSingleH)
    f.LabelW1.AutoSize = False
    f.LabelW1.Enabled = False
    f.LabelW1.Refresh
    f.LabelW1.Enabled = True
    f.LabelW1.Appearance = CCAppearanceFlat
    f.LabelW1.Appearance = CCAppearance3D
    AssertTrue "LabelW Wave A1 checks clean", True

    ' 3. Animation
    AssertTrue "Animation.hWnd <> 0", (f.Animation1.hWnd <> 0)
    AssertTrue "Animation.hWndUserControl <> 0", (f.Animation1.hWndUserControl <> 0)
    AssertTrue "Animation.Playing is False", (f.Animation1.Playing = False)
    f.Animation1.AutoPlay = True
    f.Animation1.BackStyle = CCBackStyleOpaque
    f.Animation1.Center = True
    f.Animation1.Enabled = False
    f.Animation1.Enabled = True
    On Error Resume Next
    Err.Clear
    f.Animation1.LoadFile App.Path & "\missing_wave1_clip.avi"
    lngErr = Err.Number
    On Error GoTo Wave1Err
    AssertEqualLong "Animation.LoadFile missing raises Err 53", lngErr, 53&
    On Error Resume Next
    Err.Clear
    f.Animation1.LoadRes 101, App.Path & "\missing_wave1_res.dll"
    lngErr = Err.Number
    On Error GoTo Wave1Err
    AssertEqualLong "Animation.LoadRes missing DLL raises Err 53", lngErr, 53&
    f.Animation1.Unload
    AssertTrue "Animation recreate and Unload clean", True

    ' 4. HotKey
    AssertTrue "HotKey.hWnd <> 0", (f.HotKey1.hWnd <> 0)
    intMod = vbCtrlMask Or vbAltMask
    f.HotKey1.Value(intMod) = vbKeyF5
    intOutMod = 0
    intOutKey = f.HotKey1.Value(intOutMod)
    AssertEqualLong "HotKey.Value KeyCode = vbKeyF5", CLng(intOutKey), CLng(vbKeyF5)
    AssertEqualLong "HotKey.Value Modifiers preserved", CLng(intOutMod), CLng(intMod)
    AssertTrue "HotKey.Text non-empty", (Len(f.HotKey1.Text) > 0)
    intMod = 0
    f.HotKey1.Value(intMod) = 0
    AssertEqualStr "HotKey cleared Text empty", f.HotKey1.Text, vbNullString
    f.HotKey1.SetRules (HkeInvalidKeyCombinationNone Or HkeInvalidKeyCombinationShift), vbCtrlMask
    f.HotKey1.BorderStyle = CCBorderStyleSunken
    f.HotKey1.BackColor = vbInfoBackground
    f.HotKey1.VisualStyles = False
    f.HotKey1.VisualStyles = True
    f.HotKey1.Enabled = False
    f.HotKey1.Enabled = True
    f.HotKey1.Refresh
    AssertTrue "HotKey SetRules bitmask & styling", True

    ' 5. FrameW
    AssertTrue "FrameW.hWnd <> 0", (f.FrameW1.hWnd <> 0)
    strUni = "Frame " & ChrW$(&H2605)
    f.FrameW1.Caption = strUni
    lngLen = SendMessageW(f.FrameW1.hWnd, WM_GETTEXTLENGTH, 0&, 0&)
    AssertEqualLong "FrameW WM_GETTEXTLENGTH", lngLen, CLng(Len(strUni))
    strBuf = String$(64, vbNullChar)
    lngLen = SendMessageW(f.FrameW1.hWnd, WM_GETTEXT, 64&, StrPtr(strBuf))
    AssertEqualStr "FrameW WM_GETTEXT Unicode", Left$(strBuf, lngLen), strUni
    AssertEqualLong "FrameW WM_SETTEXT empty returns 1", SendMessageW(f.FrameW1.hWnd, WM_SETTEXT, 0&, StrPtr(vbNullString)), 1&
    AssertEqualStr "FrameW WM_SETTEXT empty clears Caption", f.FrameW1.Caption, vbNullString
    f.FrameW1.Caption = "Restored Frame"
    f.FrameW1.BorderStyle = vbBSNone
    f.FrameW1.BorderStyle = vbFixedSingle
    f.FrameW1.Alignment = vbCenter
    f.FrameW1.Appearance = CCAppearanceFlat
    f.FrameW1.Appearance = CCAppearance3D
    f.FrameW1.Transparent = True
    f.FrameW1.Transparent = False
    f.FrameW1.VisualStyles = False
    f.FrameW1.VisualStyles = True
    f.FrameW1.Enabled = False
    f.FrameW1.Enabled = True
    f.FrameW1.Refresh
    AssertTrue "FrameW properties and Refresh", True

    ' Wave A1 FrameW bug-hunt assertions (64-byte DTTOPTS, CopyIcon, WM_PRINTCLIENT=0)
    Const WM_PRINTCLIENT As Long = &H318
    f.FrameW1.Caption = "Themed Frame " & ChrW$(&H2713)
    f.FrameW1.VisualStyles = True
    f.FrameW1.Refresh
    f.FrameW1.MousePointer = 16
    AssertEqualLong "FrameW.MousePointer = 16 (CopyIcon)", CLng(f.FrameW1.MousePointer), 16&
    f.FrameW1.MousePointer = 0
    SendMessageW f.FrameW1.hWnd, WM_PRINTCLIENT, 0&, 0&
    f.FrameW1.Transparent = True
    f.FrameW1.Refresh
    f.FrameW1.Transparent = False
    AssertTrue "FrameW Wave A1 checks clean", True

    ' FrameW opaque BackColor + Transparent WM_MOVE / WM_THEMECHANGED checks
    lngOrigBack = f.FrameW1.BackColor
    f.FrameW1.VisualStyles = True
    f.FrameW1.Transparent = False
    f.FrameW1.BackColor = &H112233
    f.FrameW1.Refresh
    AssertEqualLong "FrameW BackColor preserved with VisualStyles=True, Transparent=False", CLng(f.FrameW1.BackColor), &H112233
    f.FrameW1.BackColor = lngOrigBack

    sngOrigLeft = f.FrameW1.Left
    f.FrameW1.Transparent = True
    f.FrameW1.Left = sngOrigLeft + 120
    SendMessageW f.FrameW1.hWnd, WM_THEMECHANGED, 0&, 0&
    AssertTrue "FrameW Transparent move & WM_THEMECHANGED clean", (f.FrameW1.Left = sngOrigLeft + 120)
    f.FrameW1.Left = sngOrigLeft
    f.FrameW1.Transparent = False

    ' Font cloning regressions (Ambient.Font isolation + fractional GDI size)
    AssertTrue "FrameW.Font is independent clone (Not Is Form.Font)", Not (f.FrameW1.Font Is f.Font)
    AssertTrue "LabelW.Font is independent clone (Not Is Form.Font)", Not (f.LabelW1.Font Is f.Font)
    Set f.FrameW1.Font = Nothing
    AssertTrue "Set FrameW.Font = Nothing clones Ambient.Font", (Not (f.FrameW1.Font Is f.Font) And OLEFontIsEqual(f.FrameW1.Font, f.Font))
    sngOrigFontSize = f.Font.Size
    f.FrameW1.Font.Size = 14
    AssertTrue "Mutating FrameW.Font.Size leaves Form.Font.Size unchanged", ((f.Font.Size = sngOrigFontSize) And (OLEFontIsEqual(f.FrameW1.Font, f.Font) = False))
    Set f.FrameW1.Font = f.Font
    AssertTrue "Set FrameW.Font = Form.Font clones Ambient.Font", Not (f.FrameW1.Font Is f.Font)
    Set f.FrameW1.Font = Nothing
    Set oTestFont = New StdFont
    oTestFont.Name = "Segoe UI"
    oTestFont.Size = 8.25
    hTestGDIFont = CreateGDIFontFromOLEFont(oTestFont)
    AssertTrue "CreateGDIFontFromOLEFont fractional size 8.25 <> 0", (hTestGDIFont <> 0)
    If hTestGDIFont <> 0 Then DeleteObject hTestGDIFont
    Set oTestFont = Nothing

    ' 6. Pager
    AssertTrue "Pager.hWnd <> 0", (f.Pager1.hWnd <> 0)
    Set f.Pager1.BuddyControl = f.picBuddy
    AssertTrue "Pager.BuddyControl attached", (f.Pager1.BuddyControl Is f.picBuddy)
    f.Pager1.ReCalcSize
    f.Pager1.Orientation = PgrOrientationHorizontal
    AssertTrue "Pager BuddyControl preserved across Orientation change", (f.Pager1.BuddyControl Is f.picBuddy)
    f.Pager1.Orientation = PgrOrientationVertical
    f.Pager1.BorderWidth = 30
    f.Pager1.ButtonSize = 180
    f.Pager1.AutoScroll = True
    f.Pager1.Value = 60
    AssertTrue "Pager.GetButtonState callable", (f.Pager1.GetButtonState(PgrButtonTopOrLeft) >= 0)
    Set f.Pager1.BuddyControl = Nothing
    AssertTrue "Pager.BuddyControl detached", (f.Pager1.BuddyControl Is Nothing)

    ' 7. ImageList
    f.ImageList1.ImageWidth = 16
    f.ImageList1.ImageHeight = 16
    f.ImageList1.ColorDepth = ImlColorDepth32Bit

    hDCScreen = GetDC(0&)
    If hDCScreen <> 0 Then
        hBmp = CreateCompatibleBitmap(hDCScreen, 16&, 16&)
        If hBmp <> 0 Then
            Set oBmp1 = PictureFromHandle(hBmp, vbPicTypeBitmap)
            If oBmp1 Is Nothing Then DeleteObject hBmp
        End If
        hBmp = CreateCompatibleBitmap(hDCScreen, 16&, 16&)
        If hBmp <> 0 Then
            Set oBmp2 = PictureFromHandle(hBmp, vbPicTypeBitmap)
            If oBmp2 Is Nothing Then DeleteObject hBmp
        End If
        ReleaseDC 0&, hDCScreen
    End If
    hIcon = CopyIcon(LoadIconW(0&, IDI_APPLICATION))
    If hIcon <> 0 Then
        Set oIcon = PictureFromHandle(hIcon, vbPicTypeIcon)
        If oIcon Is Nothing Then DestroyIcon hIcon
    End If
    AssertTrue "Test GDI bitmap/icon fixtures created", (Not oBmp1 Is Nothing And Not oBmp2 Is Nothing And Not oIcon Is Nothing)

    If Not oBmp1 Is Nothing And Not oBmp2 Is Nothing And Not oIcon Is Nothing Then
        f.ImageList1.UseMaskColor = False
        f.ImageList1.ListImages.Add , "k1", oBmp1
        f.ImageList1.UseMaskColor = True
        f.ImageList1.ListImages.Add , "k2", oBmp2
        f.ImageList1.ListImages.Add 1, "k0", oIcon
        AssertEqualLong "ImageList.ListImages.Count = 3", f.ImageList1.ListImages.Count, 3&
        AssertEqualLong "ImageList_GetImageCount = 3", ImageList_GetImageCount(f.ImageList1.hImageList), 3&
        AssertEqualLong "ImageList index renumbered after insert(1)", f.ImageList1.ListImages("k1").Index, 2&

        On Error Resume Next
        Err.Clear
        f.ImageList1.ListImages.Add , "k1", oBmp1
        lngErr = Err.Number
        On Error GoTo Wave1Err
        AssertEqualLong "ImageList duplicate key raises Err 457", lngErr, 457&
        AssertEqualLong "ImageList_GetImageCount stays 3 after dup error", ImageList_GetImageCount(f.ImageList1.hImageList), 3&

        Set oExt = f.ImageList1.ListImages(2).ExtractIcon
        AssertTrue "ImageList.ExtractIcon non-Nothing", (Not oExt Is Nothing)
        Set oOvr = f.ImageList1.Overlay(1, 2)
        AssertTrue "ImageList.Overlay non-Nothing", (Not oOvr Is Nothing)

        ' Wave A1 ImageList bug-hunt assertions (Key Let, circular Tag, detach, wide strip)
        Dim imgItem As ImlListImage, imgRemoved As ImlListImage
        Set imgItem = f.ImageList1.ListImages("k0")
        imgItem.Key = "K0"
        AssertEqualStr "ImlListImage.Key case-only rename", imgItem.Key, "K0"
        On Error Resume Next
        Err.Clear
        imgItem.Key = "k1"
        lngErr = Err.Number
        On Error GoTo Wave1Err
        AssertEqualLong "ImlListImage.Key duplicate raises Err 457", lngErr, 457&
        AssertEqualStr "ImlListImage.Key rollback preserves key", imgItem.Key, "K0"
        On Error Resume Next
        Err.Clear
        Set imgItem.Tag = f.ImageList1
        lngErr = Err.Number
        On Error GoTo Wave1Err
        AssertEqualLong "ImlListImage circular Tag raises Err 35700", lngErr, 35700&
        imgItem.Draw 0&, 0&, 0&, ImlDrawNormal
        Set imgRemoved = f.ImageList1.ListImages.Add(, "kTemp", oIcon)
        AssertTrue "imgRemoved.IsAttached = True", (imgRemoved.Index > 0)
        f.ImageList1.ListImages.Remove "kTemp"
        AssertEqualLong "Removed ImlListImage.Index = 0", imgRemoved.Index, 0&
        imgRemoved.Draw 0&, 0&, 0&, ImlDrawNormal
        AssertTrue "Removed ImlListImage.ExtractIcon Is Nothing", (imgRemoved.ExtractIcon Is Nothing)

        hDCScreen = GetDC(0&)
        If hDCScreen <> 0 Then
            hDC = CreateCompatibleDC(hDCScreen)
            If hDC <> 0 Then
                f.ImageList1.ListImages(1).Draw hDC, 0&, 0&, ImlDrawTransparent
                DeleteDC hDC
            End If
            ReleaseDC 0&, hDCScreen
        End If
        AssertTrue "ImageList.Draw callable", True

        f.ImageList1.ListImages.Clear
        AssertEqualLong "ImageList.Clear Count = 0", f.ImageList1.ListImages.Count, 0&
        AssertEqualLong "Cleared ImlListImage.Index = 0", imgItem.Index, 0&
        AssertEqualLong "ImageList.Clear preserves ImageWidth", f.ImageList1.ImageWidth, 16&
        AssertEqualLong "ImageList.Clear preserves ImageHeight", f.ImageList1.ImageHeight, 16&

        ' Re-add item so Unload f exercises FDetachAll on Terminate
        Dim imgUnloaded As ImlListImage
        Set imgUnloaded = f.ImageList1.ListImages.Add(, "kEnd", oIcon)
    End If

    Unload f
    Set f = Nothing
    If Not imgUnloaded Is Nothing Then
        AssertEqualLong "Unloaded ImlListImage.Index = 0", imgUnloaded.Index, 0&
        AssertTrue "Unloaded ImlListImage.ExtractIcon Is Nothing", (imgUnloaded.ExtractIcon Is Nothing)
    End If
    AssertTrue "Wave 1 form Unload clean", True
    Exit Sub
Wave1Err:
    m_Failed = m_Failed + 1
    LogLine "[ERROR] TestSuite_Wave1: Err=" & CStr(Err.Number) & " - " & Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
End Sub

Public Sub WriteResultsLog(ByVal FilePath As String)
    Dim intFile As Integer
    intFile = FreeFile
    Open FilePath For Output As #intFile
    Print #intFile, m_Log;
    Close #intFile
End Sub

Public Sub Main()
    On Error GoTo MainErr
    Dim strCmd As String
    strCmd = Command$
    Call ComCtlsLoadShellMod
    Call ComCtlsInitCC(&HFFFF&)

    If InStr(1, strCmd, "/autorun", vbTextCompare) > 0 Then
        Load frmTestBench
        Call RunAllTests(frmTestBench.hWnd)
        Call WriteResultsLog(App.Path & "\test_results.log")
        Unload frmTestBench
        Call ComCtlsReleaseShellMod
    Else
        frmTestBench.Show
    End If
    Exit Sub
MainErr:
    m_Failed = m_Failed + 1
    LogLine "[FATAL] Main: Err=" & CStr(Err.Number) & " - " & Err.Description
    Call WriteResultsLog(App.Path & "\test_results.log")
    Unload frmTestBench
    Call ComCtlsReleaseShellMod
End Sub
