Attribute VB_Name = "modTestsWaveB3"
Option Explicit

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Type BITMAPINFO
    bmiHeader As BITMAPINFOHEADER
    bmiColors(0 To 3) As Byte
End Type

Private Declare Function GetTempPathW Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateDIBSection Lib "gdi32" (ByVal hDC As Long, ByRef pbmi As BITMAPINFO, ByVal iUsage As Long, ByRef ppvBits As Long, ByVal hSection As Long, ByVal dwOffset As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function IntersectClipRect Lib "gdi32" (ByVal hDC As Long, ByVal nLeftRect As Long, ByVal nTopRect As Long, ByVal nRightRect As Long, ByVal nBottomRect As Long) As Long
Private Declare Function SelectClipRgn Lib "gdi32" (ByVal hDC As Long, ByVal hRgn As Long) As Long
Private Declare Function GetPixel Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function LoadCursorW Lib "user32" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpszProgID As Long, ByRef pCLSID As Any) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

Private Const WM_SETCURSOR As Long = &H20
Private Const WM_PRINTCLIENT As Long = &H318
Private Const HTCLIENT As Long = 1
Private Const IDC_ARROW As Long = 32512&
Private Const STREAM_SEEK_END As Long = 2&
Private Const IID_IStreamStr As String = "{0000000C-0000-0000-C000-000000000046}"

Private Function GetTempDir() As String
    Dim Buf As String, nLen As Long
    Buf = String$(260, vbNullChar)
    nLen = GetTempPathW(260&, StrPtr(Buf))
    If nLen > 0 Then
        GetTempDir = Left$(Buf, nLen)
        If Right$(GetTempDir, 1) <> "\" Then GetTempDir = GetTempDir & "\"
    Else
        GetTempDir = App.Path & "\"
    End If
End Function

Public Sub TestSuite_WaveB3()
    On Error GoTo ErrHandler
    Dim f As frmWaveB3
    Dim pic1 As GDIPicture, pic2 As GDIPicture, picClone As GDIPicture, picScaled As GDIPicture
    Dim picDisp As IPictureDisp, picIcon As IPictureDisp
    Dim pngBytes() As Byte, jpgBytes() As Byte, bmpBytes() As Byte, tifBytes() As Byte, gifBytes() As Byte
    Dim badBytes(0 To 3) As Byte
    Dim oStream As IUnknown
    Dim lngErr As Long
    Dim hBmp As Long, hIcon As Long
    Dim hMemDC As Long, hDib As Long, hOldBmp As Long, pBits As Long
    Dim tBMI As BITMAPINFO, RC As RECT, hBrush As Long, px As Long
    Dim pxR As Long, pxG As Long, pxB As Long
    Dim outW As Long, outH As Long
    Dim tempPng As String, tempJpg As String
    Dim oldHWnd As Long, hArrow As Long

    LogLine vbNullString
    LogLine "--- Suite 18: Wave B3 Controls (GDIPicture / GDIPictureBox) ---"

    ' 1. GDI+ Token Refcounting & Color Helpers
    AssertEqualLong "Initial GdpTokenRefCount = 0", GdpTokenRefCount(), 0&
    AssertTrue "Initial GdpIsInitialized = False", (GdpIsInitialized() = False)

    Dim clrHalfRed As Long, clrOpaqueWhite As Long
    clrHalfRed = GdpMakeARGB(128, 255, 0, 0)
    AssertEqualLong "GdpMakeARGB(128,255,0,0) sign-safe", clrHalfRed, &H80FF0000
    clrOpaqueWhite = GdpARGBFromOLEColor(vbWhite, 255)
    AssertEqualLong "GdpARGBFromOLEColor(vbWhite, 255)", clrOpaqueWhite, &HFFFFFFFF
    AssertEqualLong "GdpARGBFromOLEColor(vbBlue, 128)", GdpARGBFromOLEColor(vbBlue, 128), &H800000FF

    Set pic1 = New GDIPicture
    AssertEqualLong "Token refcount after 1st GDIPicture = 1", GdpTokenRefCount(), 1&
    AssertTrue "GdpIsInitialized = True", GdpIsInitialized()
    Set pic2 = New GDIPicture
    AssertEqualLong "Token refcount after 2nd GDIPicture = 2", GdpTokenRefCount(), 2&
    Set pic2 = Nothing
    AssertEqualLong "Token refcount after releasing 2nd = 1", GdpTokenRefCount(), 1&

    ' 2. CreateBlank & Direct Pixel ARGB + Validation
    AssertTrue "pic1.HasImage = False initially", (pic1.HasImage = False)
    AssertTrue "CreateBlank(16, 16, HalfRed)", pic1.CreateBlank(16, 16, clrHalfRed)
    AssertTrue "pic1.HasImage = True", pic1.HasImage
    AssertTrue "pic1.Handle <> 0", (pic1.Handle <> 0)
    AssertEqualLong "pic1.Width = 16", pic1.Width, 16&
    AssertEqualLong "pic1.Height = 16", pic1.Height, 16&
    AssertTrue "pic1.HasAlpha = True", pic1.HasAlpha
    AssertEqualLong "pic1.FrameCount = 1", pic1.FrameCount, 1&
    AssertEqualLong "pic1.FrameIndex = 0", pic1.FrameIndex, 0&
    AssertEqualLong "GetPixelARGB(4,4) matches fill", pic1.GetPixelARGB(4, 4), clrHalfRed

    AssertTrue "SetPixelARGB(2,3) green semi-alpha", pic1.SetPixelARGB(2, 3, GdpMakeARGB(200, 10, 220, 30))
    AssertEqualLong "GetPixelARGB(2,3) exact readback", pic1.GetPixelARGB(2, 3), GdpMakeARGB(200, 10, 220, 30)

    On Error Resume Next
    Err.Clear
    pic1.CreateBlank 0, 16
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "CreateBlank invalid width raises Err 380", lngErr, 380&

    On Error Resume Next
    Err.Clear
    Call pic1.GetPixelARGB(16, 0)
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "GetPixelARGB out of bounds raises Err 380", lngErr, 380&

    On Error Resume Next
    Err.Clear
    pic1.FrameIndex = 1
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "FrameIndex >= FrameCount raises Err 380", lngErr, 380&

    ' 3. SaveBytes / LoadBytes / LoadStream Round-Trips (PNG, JPEG, BMP, TIFF, GIF)
    pngBytes = pic1.SaveBytes(GdpSaveFormatPNG)
    AssertTrue "SaveBytes PNG non-empty", (UBound(pngBytes) > 8)
    AssertTrue "PNG magic header", (pngBytes(0) = &H89 And pngBytes(1) = &H50 And pngBytes(2) = &H4E And pngBytes(3) = &H47)

    jpgBytes = pic1.SaveBytes(GdpSaveFormatJPEG, 85)
    AssertTrue "SaveBytes JPEG non-empty", (UBound(jpgBytes) > 8)
    AssertTrue "JPEG magic FF D8", (jpgBytes(0) = &HFF And jpgBytes(1) = &HD8)

    bmpBytes = pic1.SaveBytes(GdpSaveFormatBMP)
    AssertTrue "SaveBytes BMP header BM", (bmpBytes(0) = &H42 And bmpBytes(1) = &H4D)

    tifBytes = pic1.SaveBytes(GdpSaveFormatTIFF)
    AssertTrue "SaveBytes TIFF non-empty", (UBound(tifBytes) > 8)

    gifBytes = pic1.SaveBytes(GdpSaveFormatGIF)
    AssertTrue "SaveBytes GIF header", (gifBytes(0) = &H47 And gifBytes(1) = &H49 And gifBytes(2) = &H46)

    ' Exact trailer checks (proves SaveBytes uses stream length, NOT over-allocated GlobalSize)
    Dim uPng As Long, uJpg As Long, uGif As Long, bmpDeclSize As Long
    uPng = UBound(pngBytes)
    AssertTrue "PNG ends with exact IEND trailer (no GlobalSize padding)", _
        (uPng >= 11 And pngBytes(uPng - 7) = &H49 And pngBytes(uPng - 6) = &H45 And pngBytes(uPng - 5) = &H4E And pngBytes(uPng - 4) = &H44 _
         And pngBytes(uPng - 3) = &HAE And pngBytes(uPng - 2) = &H42 And pngBytes(uPng - 1) = &H60 And pngBytes(uPng) = &H82)
    uJpg = UBound(jpgBytes)
    AssertTrue "JPEG ends with exact FF D9 EOI", (uJpg >= 2 And jpgBytes(uJpg - 1) = &HFF And jpgBytes(uJpg) = &HD9)
    uGif = UBound(gifBytes)
    AssertTrue "GIF ends with exact 3B trailer", (uGif >= 6 And gifBytes(uGif) = &H3B)
    CopyMemory bmpDeclSize, bmpBytes(2), 4&
    AssertEqualLong "BMP BITMAPFILEHEADER.bfSize equals exact SaveBytes length", bmpDeclSize, CLng(UBound(bmpBytes) + 1)

    ' Helper edge cases: GdpInferSaveFormat folder dots, 2D array rejection, Clsid clear
    AssertEqualLong "GdpInferSaveFormat ignores dot in folder name", GdpInferSaveFormat("C:\my.jpg.folder\image"), GdpSaveFormatPNG
    AssertEqualLong "GdpInferSaveFormat forward slash ext", GdpInferSaveFormat("C:/tmp.png/photo.jpg"), GdpSaveFormatJPEG
    Dim arr2D(0 To 1, 0 To 1) As Byte, tmpStream As IUnknown, staleClsid() As Byte
    ReDim staleClsid(0 To 15) As Byte
    staleClsid(0) = &H55
    AssertTrue "GdpCreateMemoryStreamFromBytes rejects 2D array", (GdpCreateMemoryStreamFromBytes(arr2D(), tmpStream) = False)
    AssertTrue "GdpGetEncoderClsid(99) returns False", (GdpGetEncoderClsid(99, staleClsid()) = False)
    On Error Resume Next
    Err.Clear
    Dim tmpUB As Long
    tmpUB = UBound(staleClsid)
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "GdpGetEncoderClsid cleared stale array (unallocated Err 9)", lngErr, 9&

    Set pic2 = New GDIPicture
    AssertTrue "LoadBytes PNG succeeds", pic2.LoadBytes(pngBytes())
    AssertEqualLong "Loaded PNG Width = 16", pic2.Width, 16&
    AssertEqualLong "Loaded PNG Height = 16", pic2.Height, 16&
    AssertTrue "Loaded PNG HasAlpha = True", pic2.HasAlpha
    AssertEqualLong "Loaded PNG preserves semi-alpha pixel", pic2.GetPixelARGB(4, 4), clrHalfRed

    badBytes(0) = 1: badBytes(1) = 2: badBytes(2) = 3: badBytes(3) = 4
    AssertTrue "LoadBytes garbage returns False and preserves prior image", (pic2.LoadBytes(badBytes()) = False And pic2.HasImage)

    AssertTrue "Create memory stream for LoadStream", GdpCreateMemoryStreamFromBytes(pngBytes(), oStream)
    Dim picStream As GDIPicture
    Set picStream = New GDIPicture
    AssertTrue "LoadStream succeeds", picStream.LoadStream(oStream)
    AssertEqualLong "LoadStream Width = 16", picStream.Width, 16&
    AssertEqualLong "LoadStream Height = 16", picStream.Height, 16&

    ' Test LoadStream recovery when stream cursor is at EOF
    Dim iidStm(0 To 15) As Byte, pRawStm As Long, dummyPos(0 To 1) As Long
    If CLSIDFromString(StrPtr(IID_IStreamStr), iidStm(0)) = 0 Then
        If CLng(VTableCall(vbLong, ObjPtr(oStream), 1&, CLng(VarPtr(iidStm(0))), CLng(VarPtr(pRawStm)))) = 0 And pRawStm <> 0 Then
            VTableCall vbLong, pRawStm, 6&, 0&, 0&, STREAM_SEEK_END, CLng(VarPtr(dummyPos(0)))
            VTableCall vbLong, pRawStm, 3&
            Dim picRewind As GDIPicture
            Set picRewind = New GDIPicture
            AssertTrue "LoadStream recovers from EOF seek position", picRewind.LoadStream(oStream)
            AssertEqualLong "Recovered LoadStream Width = 16", picRewind.Width, 16&
            Set picRewind = Nothing
        End If
    End If
    Set picStream = Nothing
    Set oStream = Nothing

    ' 3b. Real 2-Frame Animated GIF FrameCount / FrameIndex / FrameDelayMs / Clone Sync
    Dim animGif(0 To 86) As Byte
    Dim gifHex As String, gIdx As Long
    ' 87-byte 2x2 2-frame GIF89a (Frame 0: 150ms Red, Frame 1: 250ms Blue)
    gifHex = "47494638396102000200800000FF00000000FF" & _
             "21FF0B4E45545343415045322E300301000000" & _
             "21F904000F000000" & _
             "2C000000000200020000020304000500" & _
             "21F9040019000000" & _
             "2C00000000020002000002034C120500" & _
             "3B"
    For gIdx = 0 To 86
        animGif(gIdx) = CByte("&H" & Mid$(gifHex, (gIdx * 2) + 1, 2))
    Next gIdx
    Dim picGif As GDIPicture
    Set picGif = New GDIPicture
    AssertTrue "LoadBytes 2-frame animated GIF succeeds", picGif.LoadBytes(animGif())
    AssertEqualLong "GIF FrameCount = 2", picGif.FrameCount, 2&
    AssertEqualLong "GIF FrameIndex = 0 initially", picGif.FrameIndex, 0&
    AssertEqualLong "GIF FrameDelayMs(0) = 150", picGif.FrameDelayMs(0), 150&
    AssertEqualLong "GIF FrameDelayMs(1) = 250", picGif.FrameDelayMs(1), 250&
    AssertEqualLong "GIF Frame 0 pixel is Red", (picGif.GetPixelARGB(0, 0) And &HFFFFFF), &HFF0000
    picGif.FrameIndex = 1
    AssertEqualLong "GIF FrameIndex = 1 applied", picGif.FrameIndex, 1&
    AssertEqualLong "GIF Frame 1 pixel is Blue", (picGif.GetPixelARGB(0, 0) And &HFFFFFF), &HFF&
    Dim picGifClone As GDIPicture
    Set picGifClone = picGif.Clone()
    AssertEqualLong "GIF Clone preserves FrameIndex = 1", picGifClone.FrameIndex, 1&
    Set picGifClone = Nothing
    Set picGif = Nothing

    ' 4. SaveFile / LoadFile & Zero Disk File-Lock Check
    tempPng = GetTempDir() & "vbccr_waveb3_test.png"
    tempJpg = GetTempDir() & "vbccr_waveb3_test.jpg"
    On Error Resume Next
    Kill tempPng
    Kill tempJpg
    On Error GoTo ErrHandler

    AssertTrue "SaveFile PNG (Auto)", pic1.SaveFile(tempPng, GdpSaveFormatAuto)
    AssertTrue "SaveFile JPG (Auto, Q=75)", pic1.SaveFile(tempJpg, GdpSaveFormatAuto, 75)
    AssertTrue "Saved PNG exists", FileExists(tempPng)
    AssertTrue "Saved JPG exists", FileExists(tempJpg)

    Set picStream = New GDIPicture
    AssertTrue "LoadFile PNG succeeds", picStream.LoadFile(tempPng)
    AssertEqualLong "LoadFile PNG pixel alpha preserved", picStream.GetPixelARGB(4, 4), clrHalfRed

    ' Verify GdpReadFileBytesW handles forward slashes cleanly (old unconditional \\?\ prefix broke '/')
    Dim fwdPath As String, picFwd As GDIPicture
    fwdPath = Replace$(tempPng, "\", "/")
    Set picFwd = New GDIPicture
    AssertTrue "LoadFile forward-slash path succeeds", picFwd.LoadFile(fwdPath)
    AssertEqualLong "LoadFile forward-slash Width = 16", picFwd.Width, 16&
    Set picFwd = Nothing

    ' Delete source PNG WHILE picStream still holds the image (proves zero GDI+ file lock!)
    On Error Resume Next
    Err.Clear
    Kill tempPng
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "Kill loaded PNG while GDIPicture alive succeeds (Err=0)", lngErr, 0&
    AssertTrue "Temp PNG deleted", (FileExists(tempPng) = False)
    AssertTrue "picStream still valid after source Kill", (picStream.HasImage And picStream.Width = 16)
    Kill tempJpg
    Set picStream = Nothing

    ' 5. Clone, RotateFlip, CreateScaled, SetResolution, GetScaledSize
    AssertTrue "pic2.CreateBlank(20, 10)", pic2.CreateBlank(20, 10, GdpMakeARGB(255, 40, 80, 120))
    Set picClone = pic2.Clone()
    AssertTrue "Clone non-Nothing and HasImage", (Not picClone Is Nothing And picClone.HasImage)
    AssertTrue "Clone.RotateFlip(90)", picClone.RotateFlip(GdpRotate90FlipNone)
    AssertEqualLong "Rotated Width = 10", picClone.Width, 10&
    AssertEqualLong "Rotated Height = 20", picClone.Height, 20&
    AssertEqualLong "Original pic2 Width unchanged = 20", pic2.Width, 20&

    On Error Resume Next
    Err.Clear
    picClone.RotateFlip 99
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "RotateFlip invalid mode raises Err 380", lngErr, 380&

    Set picScaled = pic2.CreateScaled(40, 40, True, GdpInterpolationHighQualityBicubic)
    AssertTrue "CreateScaled(40,40, Fit) succeeds", (Not picScaled Is Nothing And picScaled.HasImage)
    AssertEqualLong "CreateScaled Fit Width = 40", picScaled.Width, 40&
    AssertEqualLong "CreateScaled Fit Height = 20", picScaled.Height, 20&
    AssertTrue "CreateScaled SetResolution(144, 144)", picScaled.SetResolution(144!, 144!)
    AssertTrue "DpiX = 144", (Abs(picScaled.DpiX - 144!) < 0.01!)
    AssertTrue "DpiY = 144", (Abs(picScaled.DpiY - 144!) < 0.01!)

    ' Verify CreateScaled preserves source DPI automatically
    Dim picScaledDpi As GDIPicture
    Set picScaledDpi = picScaled.CreateScaled(20, 20)
    AssertTrue "CreateScaled preserves source DpiX = 144", (Abs(picScaledDpi.DpiX - 144!) < 0.01!)
    AssertTrue "CreateScaled preserves source DpiY = 144", (Abs(picScaledDpi.DpiY - 144!) < 0.01!)
    Set picScaledDpi = Nothing

    pic2.GetScaledSize 100, 100, outW, outH, GdpScaleModeFill
    AssertEqualLong "GetScaledSize Fill Width = 200", outW, 200&
    AssertEqualLong "GetScaledSize Fill Height = 100", outH, 100&

    ' 6. HBITMAP / HICON / IPictureDisp Interop
    hBmp = pic1.ToHBitmap(vbBlue)
    AssertTrue "ToHBitmap <> 0", (hBmp <> 0)
    If hBmp <> 0 Then DeleteObject hBmp

    hIcon = pic1.ToHIcon()
    AssertTrue "ToHIcon <> 0", (hIcon <> 0)
    If hIcon <> 0 Then
        Dim picFromIco As GDIPicture
        Set picFromIco = New GDIPicture
        AssertTrue "FromHIcon succeeds", picFromIco.FromHIcon(hIcon)
        AssertEqualLong "FromHIcon Width = 16", picFromIco.Width, 16&
        Set picFromIco = Nothing
        DestroyIcon hIcon
    End If

    Set picDisp = pic2.ToIPictureDisp(vbWhite)
    AssertTrue "ToIPictureDisp non-Nothing", (Not picDisp Is Nothing)
    Set picIcon = pic1.ToIconPicture()
    AssertTrue "ToIconPicture non-Nothing", (Not picIcon Is Nothing)

    Set picClone = New GDIPicture
    AssertTrue "FromPicture(bitmap) succeeds", picClone.FromPicture(picDisp)
    AssertEqualLong "FromPicture(bitmap) Width = 20", picClone.Width, 20&
    AssertTrue "FromPicture(icon) succeeds", picClone.FromPicture(picIcon)
    AssertEqualLong "FromPicture(icon) Width = 16", picClone.Width, 16&
    Set picDisp = Nothing
    Set picIcon = Nothing
    Set picClone = Nothing
    Set picScaled = Nothing

    ' 7. DrawToDC Alpha Blending + Opacity + Crop + Rotation on Offscreen 32-bit DIB
    hMemDC = CreateCompatibleDC(0&)
    AssertTrue "CreateCompatibleDC for DrawToDC test", (hMemDC <> 0)
    If hMemDC <> 0 Then
        With tBMI.bmiHeader
            .biSize = 40
            .biWidth = 32
            .biHeight = -32
            .biPlanes = 1
            .biBitCount = 32
            .biCompression = 0
        End With
        hDib = CreateDIBSection(hMemDC, tBMI, 0&, pBits, 0&, 0&)
        AssertTrue "CreateDIBSection <> 0", (hDib <> 0)
        If hDib <> 0 Then
            hOldBmp = SelectObject(hMemDC, hDib)

            ' Case A: 50% alpha red (A=128,R=255,G=0,B=0) over solid blue RGB(0,0,255)
            RC.Left = 0: RC.Top = 0: RC.Right = 32: RC.Bottom = 32
            hBrush = CreateSolidBrush(vbBlue)
            FillRect hMemDC, RC, hBrush
            DeleteObject hBrush

            AssertTrue "DrawToDC(pic1 50% alpha red) returns True", pic1.DrawToDC(hMemDC, 0, 0, 16, 16, GdpScaleModeActualSize, GdpInterpolationNearestNeighbor, 255)
            px = GetPixel(hMemDC, 8, 8)
            pxR = px And &HFF&
            pxG = (px And &HFF00&) \ &H100&
            pxB = (px And &HFF0000) \ &H10000
            AssertTrue "Alpha blend R ~ 128 (" & CStr(pxR) & ")", (pxR >= 124 And pxR <= 132)
            AssertTrue "Alpha blend G ~ 0 (" & CStr(pxG) & ")", (pxG <= 2)
            AssertTrue "Alpha blend B ~ 127 (" & CStr(pxB) & ")", (pxB >= 123 And pxB <= 131)

            ' Case B: Opaque white drawn at Opacity=128 over black RGB(0,0,0)
            hBrush = CreateSolidBrush(vbBlack)
            FillRect hMemDC, RC, hBrush
            DeleteObject hBrush

            AssertTrue "pic2.CreateBlank(8,8, OpaqueWhite)", pic2.CreateBlank(8, 8, GdpMakeARGB(255, 255, 255, 255))
            AssertTrue "DrawToDC Opacity=128 Stretch", pic2.DrawToDC(hMemDC, 0, 0, 16, 16, GdpScaleModeStretch, GdpInterpolationNearestNeighbor, 128)
            px = GetPixel(hMemDC, 8, 8)
            pxR = px And &HFF&
            AssertTrue "Opacity=128 blend R ~ 128 (" & CStr(pxR) & ")", (pxR >= 124 And pxR <= 132)

            ' Case C: ScaleMode Fill, Center, Tile, Source Crop, RotationDegrees, Opacity=0 no-op, hDC=0
            AssertTrue "DrawToDC ScaleMode=Fill", pic2.DrawToDC(hMemDC, 0, 0, 24, 12, GdpScaleModeFill, GdpInterpolationHighQualityBicubic, 200)
            AssertTrue "DrawToDC ScaleMode=Center", pic2.DrawToDC(hMemDC, 0, 0, 24, 24, GdpScaleModeCenter, GdpInterpolationDefault, 255)
            AssertTrue "DrawToDC ScaleMode=Tile + Crop", pic2.DrawToDC(hMemDC, 0, 0, 24, 24, GdpScaleModeTile, GdpInterpolationNearestNeighbor, 255, 1, 1, 4, 4)
            AssertTrue "DrawToDC RotationDegrees=45", pic2.DrawToDC(hMemDC, 4, 4, 20, 20, GdpScaleModeFit, GdpInterpolationHighQualityBicubic, 255, 0, 0, -1, -1, 45!)
            AssertTrue "DrawToDC Opacity=0 returns True", pic2.DrawToDC(hMemDC, 0, 0, 8, 8, GdpScaleModeActualSize, GdpInterpolationDefault, 0)
            AssertTrue "DrawToDC hDC=0 returns False", (pic2.DrawToDC(0&, 0, 0) = False)

            ' Case D: CombineModeIntersect preserves caller's existing clip region
            hBrush = CreateSolidBrush(vbBlue)
            FillRect hMemDC, RC, hBrush
            DeleteObject hBrush
            Dim picRedBig As GDIPicture
            Set picRedBig = New GDIPicture
            picRedBig.CreateBlank 32, 32, GdpMakeARGB(255, 255, 0, 0)
            IntersectClipRect hMemDC, 0, 0, 8, 8
            AssertTrue "DrawToDC ActualSize inside caller clip", picRedBig.DrawToDC(hMemDC, 0, 0, 32, 32, GdpScaleModeActualSize, GdpInterpolationNearestNeighbor)
            SelectClipRgn hMemDC, 0&
            AssertEqualLong "Clip preserved inside (4,4) is Red", GetPixel(hMemDC, 4, 4), vbRed
            AssertEqualLong "Clip preserved outside (20,20) remains Blue", GetPixel(hMemDC, 20, 20), vbBlue
            AssertTrue "DrawToDC SrcWidth=&H7FFFFFFF safe no overflow", picRedBig.DrawToDC(hMemDC, 0, 0, 8, 8, GdpScaleModeFit, GdpInterpolationNearestNeighbor, 255, 2, 2, &H7FFFFFFF, &H7FFFFFFF)
            Set picRedBig = Nothing

            ' Case E: Non-flipped Tile Brush check (2x2 pattern: top-left Red, others Green)
            Dim picTile As GDIPicture
            Set picTile = New GDIPicture
            picTile.CreateBlank 2, 2, GdpMakeARGB(255, 0, 255, 0)
            picTile.SetPixelARGB 0, 0, GdpMakeARGB(255, 255, 0, 0)
            AssertTrue "DrawToDC Tile 16x16", picTile.DrawToDC(hMemDC, 0, 0, 16, 16, GdpScaleModeTile, GdpInterpolationNearestNeighbor)
            AssertEqualLong "Tile (0,0) = Red", GetPixel(hMemDC, 0, 0), vbRed
            AssertEqualLong "Tile (1,0) = Green (unflipped)", GetPixel(hMemDC, 1, 0), vbGreen
            AssertEqualLong "Tile (2,0) = Red (repeat)", GetPixel(hMemDC, 2, 0), vbRed
            AssertEqualLong "Tile (3,0) = Green (no WrapModeTileFlipXY)", GetPixel(hMemDC, 3, 0), vbGreen
            Set picTile = Nothing

            ' Case F: Odd-sized 15x15 90-degree rotation
            Dim picOdd As GDIPicture
            Set picOdd = New GDIPicture
            picOdd.CreateBlank 15, 15, GdpMakeARGB(255, 255, 255, 255)
            picOdd.SetPixelARGB 0, 0, GdpMakeARGB(255, 0, 0, 255)
            AssertTrue "DrawToDC odd 15x15 Rotation=90", picOdd.DrawToDC(hMemDC, 2, 2, 15, 15, GdpScaleModeActualSize, GdpInterpolationNearestNeighbor, 255, 0, 0, -1, -1, 90!)
            Set picOdd = Nothing

            SelectObject hMemDC, hOldBmp
            DeleteObject hDib
        End If
        DeleteDC hMemDC
    End If

    Set pic1 = Nothing
    Set pic2 = Nothing
    AssertEqualLong "Token refcount drops back to 0 after freeing local pictures", GdpTokenRefCount(), 0&

    ' 8. GDIPictureBox Control Lifecycle, Properties, AutoSize, Empty MouseIcon Guard & Unload
    Set f = New frmWaveB3
    Load f
    f.Show

    AssertTrue "picMain.hWnd <> 0", (f.picMain.hWnd <> 0)
    AssertEqualLong "picMain.hWnd = hWndUserControl", f.picMain.hWnd, f.picMain.hWndUserControl
    AssertTrue "picMain SubclassIsAttached", SubclassIsAttached(f.picMain.hWnd, f.picMain.object)
    AssertTrue "picMain.HasImage = False initially", (f.picMain.HasImage = False)
    AssertEqualLong "picMain default Opacity = 255", CLng(f.picMain.Opacity), 255&
    AssertEqualLong "picMain default ScaleMode = Fit", f.picMain.ScaleMode, GdpScaleModeFit
    AssertEqualLong "picMain default Interpolation = HighQualityBicubic", f.picMain.Interpolation, GdpInterpolationHighQualityBicubic
    AssertTrue "picTransparent.Transparent = True", f.picTransparent.Transparent

    Set pic1 = New GDIPicture
    pic1.CreateBlank 48, 36, GdpMakeARGB(180, 30, 140, 220)
    f.PictureChangedCount = 0
    Set f.picMain.Picture = pic1
    AssertEqualLong "Assign Picture raises PictureChanged", f.PictureChangedCount, 1&
    AssertTrue "picMain.HasImage = True", f.picMain.HasImage
    AssertEqualLong "picMain.ImageWidth = 48", f.picMain.ImageWidth, 48&
    AssertEqualLong "picMain.ImageHeight = 36", f.picMain.ImageHeight, 36&

    ' Test AutoSize with BorderStyle=None then BorderStyle=Sunken (ClientWidth/ClientHeight stays exact!)
    f.picMain.BorderStyle = CCBorderStyleNone
    f.picMain.DPIScale = False
    f.picMain.AutoSize = True
    AssertEqualLong "AutoSize Border=None ClientWidth = 48", f.picMain.ClientWidth, 48&
    AssertEqualLong "AutoSize Border=None ClientHeight = 36", f.picMain.ClientHeight, 36&
    f.picMain.BorderStyle = CCBorderStyleSunken
    AssertEqualLong "AutoSize Border=Sunken ClientWidth = 48", f.picMain.ClientWidth, 48&
    AssertEqualLong "AutoSize Border=Sunken ClientHeight = 36", f.picMain.ClientHeight, 36&
    f.picMain.AutoSize = False

    ' LoadBytes & properties & empty MouseIcon WM_SETCURSOR guard
    AssertTrue "picTransparent.LoadBytes(pngBytes)", f.picTransparent.LoadBytes(pngBytes())
    AssertEqualLong "picTransparent.ImageWidth = 16", f.picTransparent.ImageWidth, 16&
    f.picMain.ScaleMode = GdpScaleModeCenter
    f.picMain.Interpolation = GdpInterpolationNearestNeighbor
    f.picMain.Opacity = 180
    f.picMain.RotationDegrees = 15!
    f.picMain.Transparent = True
    f.picMain.VisualStyles = False
    f.picMain.VisualStyles = True
    f.picMain.Enabled = False
    f.picMain.Refresh
    f.picMain.Enabled = True

    On Error Resume Next
    Err.Clear
    f.picMain.ScaleMode = 99
    lngErr = Err.Number
    On Error GoTo ErrHandler
    AssertEqualLong "GDIPictureBox invalid ScaleMode raises Err 380", lngErr, 380&

    f.picMain.MousePointer = 99
    Set f.picMain.MouseIcon = Nothing
    hArrow = LoadCursorW(0&, IDC_ARROW)
    If hArrow <> 0 Then SetCursor hArrow
    SendMessageW f.picMain.hWnd, WM_SETCURSOR, f.picMain.hWnd, HTCLIENT
    AssertTrue "GDIPictureBox empty MouseIcon WM_SETCURSOR preserves cursor", (GetCursor() <> 0)
    f.picMain.MousePointer = 0

    f.PictureChangedCount = 0
    f.picMain.Clear
    AssertEqualLong "picMain.Clear raises PictureChanged", f.PictureChangedCount, 1&
    AssertTrue "picMain.HasImage = False after Clear", (f.picMain.HasImage = False)

    ' Extender wrappers & LoadStream & LastStatus on GDIPictureBox
    f.picMain.ToolTipText = "HardenedTip"
    AssertEqualStr "ToolTipText Extender wrapper works", f.picMain.ToolTipText, "HardenedTip"
    f.picMain.Move f.picMain.Left, f.picMain.Top, 3600, 2700
    AssertTrue "LoadFile invalid path returns False", (f.picMain.LoadFile(GetTempDir() & "definitely_missing_xyz_999.png") = False)
    AssertTrue "LastStatus <> 0 after failed LoadFile", (f.picMain.LastStatus <> 0)

    AssertTrue "Create stream for picMain.LoadStream", GdpCreateMemoryStreamFromBytes(pngBytes(), oStream)
    f.PictureChangedCount = 0
    AssertTrue "picMain.LoadStream succeeds", f.picMain.LoadStream(oStream)
    AssertEqualLong "picMain.LoadStream raises PictureChanged", f.PictureChangedCount, 1&
    AssertEqualLong "picMain.LastStatus = 0 after LoadStream", f.picMain.LastStatus, 0&
    Set oStream = Nothing

    ' Same-reference Set Picture does not double-fire PictureChanged
    Dim curPic As GDIPicture
    Set curPic = f.picMain.Picture
    f.PictureChangedCount = 0
    Set f.picMain.Picture = curPic
    AssertEqualLong "Same-object Set Picture skips redundant PictureChanged", f.PictureChangedCount, 0&
    Set curPic = Nothing

    ' Transparent background test on BorderStyle=Sunken with both VisualStyles=True and False
    f.picTransparent.Clear
    f.picTransparent.BackColor = vbRed
    f.picTransparent.BorderStyle = CCBorderStyleSunken
    f.picTransparent.VisualStyles = True
    f.picTransparent.Transparent = True
    hMemDC = CreateCompatibleDC(0&)
    If hMemDC <> 0 Then
        With tBMI.bmiHeader
            .biSize = 40
            .biWidth = 64
            .biHeight = -32
            .biPlanes = 1
            .biBitCount = 32
            .biCompression = 0
        End With
        hDib = CreateDIBSection(hMemDC, tBMI, 0&, pBits, 0&, 0&)
        If hDib <> 0 Then
            hOldBmp = SelectObject(hMemDC, hDib)
            SendMessageW f.picTransparent.hWnd, WM_PRINTCLIENT, hMemDC, 0&
            px = GetPixel(hMemDC, 2, 2)
            pxR = px And &HFF&
            pxG = (px And &HFF00&) \ &H100&
            pxB = (px And &HFF0000) \ &H10000
            AssertTrue "Transparent Sunken VisualStyles=True R~192 (" & CStr(pxR) & "," & CStr(pxG) & "," & CStr(pxB) & ")", (pxR >= 180 And pxR <= 210 And pxG >= 195 And pxG <= 225 And pxB >= 210 And pxB <= 240)

            f.picTransparent.VisualStyles = False
            SendMessageW f.picTransparent.hWnd, WM_PRINTCLIENT, hMemDC, 0&
            px = GetPixel(hMemDC, 2, 2)
            pxR = px And &HFF&
            pxG = (px And &HFF00&) \ &H100&
            pxB = (px And &HFF0000) \ &H10000
            AssertTrue "Transparent Sunken VisualStyles=False R~192 (" & CStr(pxR) & "," & CStr(pxG) & "," & CStr(pxB) & ")", (pxR >= 180 And pxR <= 210 And pxG >= 195 And pxG <= 225 And pxB >= 210 And pxB <= 240)
            f.picTransparent.VisualStyles = True

            SelectObject hMemDC, hOldBmp
            DeleteObject hDib
        End If
        DeleteDC hMemDC
    End If

    Set pic1 = Nothing
    oldHWnd = f.picMain.hWnd
    f.Hide
    Unload f
    Set f = Nothing
    AssertEqualLong "picMain HWND destroyed on Unload", IsWindow(oldHWnd), 0&
    AssertEqualLong "Final GdpTokenRefCount = 0 (zero GDI+ leaks)", GdpTokenRefCount(), 0&
    AssertTrue "Final GdpIsInitialized = False", (GdpIsInitialized() = False)
    Exit Sub
ErrHandler:
    RecordSuiteError "TestSuite_WaveB3", Err.Number, Err.Description
    On Error Resume Next
    If Not f Is Nothing Then
        Unload f
        Set f = Nothing
    End If
    Set pic1 = Nothing
    Set pic2 = Nothing
    Set picClone = Nothing
    Set picScaled = Nothing
End Sub
