VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "GDIPicture"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Type ColorMatrix
    m(0 To 4, 0 To 4) As Single
End Type

Private Type GpEncoderParameter
    ParamGuid(0 To 15) As Byte
    NumberOfValues As Long
    ParamType As Long
    ValuePtr As Long
End Type

Private Type GpEncoderParameters
    Count As Long
    Parameter As GpEncoderParameter
End Type

Private Type GpPropertyItem
    Id As Long
    Length As Long
    PropType As Integer
    Pad As Integer
    ValuePtr As Long
End Type

Private Type ULARGE_INTEGER
    LowPart As Long
    HighPart As Long
End Type

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalSize Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpszProgID As Long, ByRef pCLSID As Any) As Long
Private Declare Function CreateStreamOnHGlobal Lib "ole32" (ByVal hGlobal As Long, ByVal fDeleteOnRelease As Long, ByRef ppstm As IUnknown) As Long
Private Declare Function GetHGlobalFromStream Lib "ole32" (ByVal pstm As Long, ByRef phglobal As Long) As Long

Private Declare Function GdipDisposeImage Lib "gdiplus" (ByVal Image As Long) As Long
Private Declare Function GdipCloneImage Lib "gdiplus" (ByVal Image As Long, ByRef CloneImage As Long) As Long
Private Declare Function GdipCreateBitmapFromStream Lib "gdiplus" (ByVal Stream As Long, ByRef Bitmap As Long) As Long
Private Declare Function GdipCreateBitmapFromHBITMAP Lib "gdiplus" (ByVal hbm As Long, ByVal hPal As Long, ByRef Bitmap As Long) As Long
Private Declare Function GdipCreateBitmapFromHICON Lib "gdiplus" (ByVal hIcon As Long, ByRef Bitmap As Long) As Long
Private Declare Function GdipCreateBitmapFromScan0 Lib "gdiplus" (ByVal Width As Long, ByVal Height As Long, ByVal Stride As Long, ByVal Format As Long, ByVal Scan0 As Long, ByRef Bitmap As Long) As Long
Private Declare Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal Bitmap As Long, ByRef hbmReturn As Long, ByVal background As Long) As Long
Private Declare Function GdipCreateHICONFromBitmap Lib "gdiplus" (ByVal Bitmap As Long, ByRef hIconReturn As Long) As Long
Private Declare Function GdipGetImageWidth Lib "gdiplus" (ByVal Image As Long, ByRef Width As Long) As Long
Private Declare Function GdipGetImageHeight Lib "gdiplus" (ByVal Image As Long, ByRef Height As Long) As Long
Private Declare Function GdipGetImageHorizontalResolution Lib "gdiplus" (ByVal Image As Long, ByRef Resolution As Single) As Long
Private Declare Function GdipGetImageVerticalResolution Lib "gdiplus" (ByVal Image As Long, ByRef Resolution As Single) As Long
Private Declare Function GdipBitmapSetResolution Lib "gdiplus" (ByVal Bitmap As Long, ByVal xdpi As Single, ByVal ydpi As Single) As Long
Private Declare Function GdipGetImagePixelFormat Lib "gdiplus" (ByVal Image As Long, ByRef Format As Long) As Long
Private Declare Function GdipBitmapGetPixel Lib "gdiplus" (ByVal Bitmap As Long, ByVal X As Long, ByVal Y As Long, ByRef ColorARGB As Long) As Long
Private Declare Function GdipBitmapSetPixel Lib "gdiplus" (ByVal Bitmap As Long, ByVal X As Long, ByVal Y As Long, ByVal ColorARGB As Long) As Long
Private Declare Function GdipImageRotateFlip Lib "gdiplus" (ByVal Image As Long, ByVal rfType As Long) As Long
Private Declare Function GdipSaveImageToFile Lib "gdiplus" (ByVal Image As Long, ByVal FileName As Long, ByRef clsidEncoder As Any, ByRef EncoderParams As Any) As Long
Private Declare Function GdipSaveImageToStream Lib "gdiplus" (ByVal Image As Long, ByVal Stream As Long, ByRef clsidEncoder As Any, ByRef EncoderParams As Any) As Long
Private Declare Function GdipImageGetFrameDimensionsCount Lib "gdiplus" (ByVal Image As Long, ByRef Count As Long) As Long
Private Declare Function GdipImageGetFrameDimensionsList Lib "gdiplus" (ByVal Image As Long, ByRef dimensionIDs As Any, ByVal Count As Long) As Long
Private Declare Function GdipImageGetFrameCount Lib "gdiplus" (ByVal Image As Long, ByRef dimensionID As Any, ByRef Count As Long) As Long
Private Declare Function GdipImageSelectActiveFrame Lib "gdiplus" (ByVal Image As Long, ByRef dimensionID As Any, ByVal FrameIndex As Long) As Long
Private Declare Function GdipGetPropertyItemSize Lib "gdiplus" (ByVal Image As Long, ByVal propId As Long, ByRef Size As Long) As Long
Private Declare Function GdipGetPropertyItem Lib "gdiplus" (ByVal Image As Long, ByVal propId As Long, ByVal Size As Long, ByRef Buffer As Any) As Long

Private Declare Function GdipCreateFromHDC Lib "gdiplus" (ByVal hDC As Long, ByRef Graphics As Long) As Long
Private Declare Function GdipGetImageGraphicsContext Lib "gdiplus" (ByVal Image As Long, ByRef Graphics As Long) As Long
Private Declare Function GdipDeleteGraphics Lib "gdiplus" (ByVal Graphics As Long) As Long
Private Declare Function GdipGraphicsClear Lib "gdiplus" (ByVal Graphics As Long, ByVal ColorARGB As Long) As Long
Private Declare Function GdipSetInterpolationMode Lib "gdiplus" (ByVal Graphics As Long, ByVal InterpolationMode As Long) As Long
Private Declare Function GdipSetSmoothingMode Lib "gdiplus" (ByVal Graphics As Long, ByVal SmoothingMode As Long) As Long
Private Declare Function GdipSetPixelOffsetMode Lib "gdiplus" (ByVal Graphics As Long, ByVal PixelOffsetMode As Long) As Long
Private Declare Function GdipSetClipRectI Lib "gdiplus" (ByVal Graphics As Long, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, ByVal Height As Long, ByVal CombineMode As Long) As Long
Private Declare Function GdipSaveGraphics Lib "gdiplus" (ByVal Graphics As Long, ByRef State As Long) As Long
Private Declare Function GdipRestoreGraphics Lib "gdiplus" (ByVal Graphics As Long, ByVal State As Long) As Long
Private Declare Function GdipTranslateWorldTransform Lib "gdiplus" (ByVal Graphics As Long, ByVal dx As Single, ByVal dy As Single, ByVal Order As Long) As Long
Private Declare Function GdipRotateWorldTransform Lib "gdiplus" (ByVal Graphics As Long, ByVal Angle As Single, ByVal Order As Long) As Long
Private Declare Function GdipCreateImageAttributes Lib "gdiplus" (ByRef imageattr As Long) As Long
Private Declare Function GdipDisposeImageAttributes Lib "gdiplus" (ByVal imageattr As Long) As Long
Private Declare Function GdipSetImageAttributesColorMatrix Lib "gdiplus" (ByVal imageattr As Long, ByVal ColorAdjustType As Long, ByVal enableFlag As Long, ByRef ColorMatrix As ColorMatrix, ByVal grayMatrix As Long, ByVal Flags As Long) As Long
Private Declare Function GdipSetImageAttributesWrapMode Lib "gdiplus" (ByVal imageattr As Long, ByVal Wrap As Long, ByVal argb As Long, ByVal Clamp As Long) As Long
Private Declare Function GdipDrawImageRectRectI Lib "gdiplus" (ByVal Graphics As Long, ByVal Image As Long, ByVal dstX As Long, ByVal dstY As Long, ByVal dstWidth As Long, ByVal dstHeight As Long, ByVal srcX As Long, ByVal srcY As Long, ByVal srcWidth As Long, ByVal srcHeight As Long, ByVal srcUnit As Long, ByVal imageAttributes As Long, ByVal callback As Long, ByVal callbackData As Long) As Long
Private Declare Function GdipDrawImageRectRect Lib "gdiplus" (ByVal Graphics As Long, ByVal Image As Long, ByVal dstX As Single, ByVal dstY As Single, ByVal dstWidth As Single, ByVal dstHeight As Single, ByVal srcX As Single, ByVal srcY As Single, ByVal srcWidth As Single, ByVal srcHeight As Single, ByVal srcUnit As Long, ByVal imageAttributes As Long, ByVal callback As Long, ByVal callbackData As Long) As Long
Private Declare Function GdipCreateTextureIAI Lib "gdiplus" (ByVal Image As Long, ByVal imageAttributes As Long, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, ByVal Height As Long, ByRef Texture As Long) As Long
Private Declare Function GdipTranslateTextureTransform Lib "gdiplus" (ByVal Brush As Long, ByVal dx As Single, ByVal dy As Single, ByVal Order As Long) As Long
Private Declare Function GdipScaleTextureTransform Lib "gdiplus" (ByVal Brush As Long, ByVal sx As Single, ByVal sy As Single, ByVal Order As Long) As Long
Private Declare Function GdipRotateTextureTransform Lib "gdiplus" (ByVal Brush As Long, ByVal Angle As Single, ByVal Order As Long) As Long
Private Declare Function GdipFillRectangleI Lib "gdiplus" (ByVal Graphics As Long, ByVal Brush As Long, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, ByVal Height As Long) As Long
Private Declare Function GdipDeleteBrush Lib "gdiplus" (ByVal Brush As Long) As Long

Private Const PixelFormatAlpha As Long = &H40000
Private Const PixelFormatPAlpha As Long = &H80000
Private Const PixelFormat32bppARGB As Long = &H26200A
Private Const UnitPixel As Long = 2&
Private Const CombineModeReplace As Long = 0&
Private Const CombineModeIntersect As Long = 1&
Private Const MatrixOrderPrepend As Long = 0&
Private Const SmoothingModeNone As Long = 0&
Private Const SmoothingModeAntiAlias As Long = 4&
Private Const PixelOffsetModeHalf As Long = 4&
Private Const WrapModeTile As Long = 0&
Private Const WrapModeTileFlipXY As Long = 3&
Private Const ColorAdjustTypeDefault As Long = 0&
Private Const ColorMatrixFlagsDefault As Long = 0&
Private Const PropertyTagFrameDelay As Long = &H5100&
Private Const STREAM_SEEK_SET As Long = 0&
Private Const STREAM_SEEK_CUR As Long = 1&
Private Const STREAM_SEEK_END As Long = 2&
Private Const EncoderQualityGuid As String = "{1D5BE4B5-FA4A-452D-9CDD-5DB35105E7EB}"
Private Const IID_IStreamStr As String = "{0000000C-0000-0000-C000-000000000046}"

Private m_HasToken As Boolean
Private m_hImage As Long
Private m_BackingStream As IUnknown
Private m_LastStatus As Long
Private m_FrameCount As Long
Private m_FrameIndex As Long
Private m_HasFrameDim As Boolean
Private m_FrameDimGuid(0 To 15) As Byte

Private Sub Class_Initialize()
    m_HasToken = GdpAcquireToken()
End Sub

Private Sub Class_Terminate()
    Call Dispose
    If m_HasToken = True Then
        m_HasToken = False
        Call GdpReleaseToken
    End If
End Sub

Private Function EnsureToken() As Boolean
    If m_HasToken = False Then m_HasToken = GdpAcquireToken()
    EnsureToken = m_HasToken
End Function

Friend Property Get FHasToken() As Boolean
    FHasToken = EnsureToken()
End Property

Private Function QueryIStreamPtr(ByVal StreamObj As IUnknown) As Long
    If StreamObj Is Nothing Then Exit Function
    Dim IIDStream(0 To 15) As Byte
    If CLSIDFromString(StrPtr(IID_IStreamStr), IIDStream(0)) <> 0 Then Exit Function
    Dim pIStream As Long, hr As Long
    hr = CLng(VTableCall(vbLong, ObjPtr(StreamObj), 1&, CLng(VarPtr(IIDStream(0))), CLng(VarPtr(pIStream))))
    If hr = 0 And pIStream <> 0 Then QueryIStreamPtr = pIStream
End Function

Private Function StreamSeek(ByVal pIStream As Long, ByVal OffsetLow As Long, ByVal OffsetHigh As Long, ByVal Origin As Long, ByRef NewPos As ULARGE_INTEGER) As Boolean
    If pIStream = 0 Then Exit Function
    Dim hr As Long
    hr = CLng(VTableCall(vbLong, pIStream, 6&, OffsetLow, OffsetHigh, Origin, CLng(VarPtr(NewPos))))
    StreamSeek = CBool(hr = 0)
End Function

Private Function ClampDimLong(ByVal ValDbl As Double) As Long
    If ValDbl < 1# Then
        ClampDimLong = 1&
    ElseIf ValDbl > 2147483647# Then
        ClampDimLong = 2147483647
    Else
        ClampDimLong = CLng(ValDbl)
    End If
End Function

Public Sub Dispose()
    If m_hImage <> 0 Then
        GdipDisposeImage m_hImage
        m_hImage = 0
    End If
    Set m_BackingStream = Nothing
    m_FrameCount = 0
    m_FrameIndex = 0
    m_HasFrameDim = False
End Sub

Private Sub SwapImage(ByVal NewHandle As Long, Optional ByVal NewStream As IUnknown = Nothing)
    If m_hImage <> 0 Then
        GdipDisposeImage m_hImage
        m_hImage = 0
    End If
    Set m_BackingStream = NewStream
    m_hImage = NewHandle
    m_FrameCount = 0
    m_FrameIndex = 0
    m_HasFrameDim = False
    Call QueryFrameInfo
End Sub

Friend Sub FAttachHandle(ByVal hImage As Long, Optional ByVal BackingStream As IUnknown = Nothing)
    Call SwapImage(hImage, BackingStream)
End Sub

Private Sub QueryFrameInfo()
    m_FrameCount = 0
    m_FrameIndex = 0
    m_HasFrameDim = False
    If m_hImage = 0 Then Exit Sub

    Dim DimCount As Long
    If GdipImageGetFrameDimensionsCount(m_hImage, DimCount) = 0 And DimCount > 0 Then
        Dim DimList() As Byte
        ReDim DimList(0 To (DimCount * 16) - 1) As Byte
        If GdipImageGetFrameDimensionsList(m_hImage, DimList(0), DimCount) = 0 Then
            CopyMemory m_FrameDimGuid(0), DimList(0), 16
            m_HasFrameDim = True
            Dim FrmCount As Long
            If GdipImageGetFrameCount(m_hImage, m_FrameDimGuid(0), FrmCount) = 0 And FrmCount > 0 Then
                m_FrameCount = FrmCount
            End If
        End If
    End If
    If m_FrameCount <= 0 Then m_FrameCount = 1
End Sub

Public Property Get HasImage() As Boolean
    HasImage = CBool(m_hImage <> 0)
End Property

Public Property Get Handle() As Long
    Handle = m_hImage
End Property

Public Property Get LastStatus() As Long
    LastStatus = m_LastStatus
End Property

Public Property Get Width() As Long
    If m_hImage = 0 Then Exit Property
    Dim W As Long
    m_LastStatus = GdipGetImageWidth(m_hImage, W)
    If m_LastStatus = 0 Then Width = W
End Property

Public Property Get Height() As Long
    If m_hImage = 0 Then Exit Property
    Dim H As Long
    m_LastStatus = GdipGetImageHeight(m_hImage, H)
    If m_LastStatus = 0 Then Height = H
End Property

Public Property Get DpiX() As Single
    If m_hImage = 0 Then Exit Property
    Dim Res As Single
    m_LastStatus = GdipGetImageHorizontalResolution(m_hImage, Res)
    If m_LastStatus = 0 Then DpiX = Res
End Property

Public Property Get DpiY() As Single
    If m_hImage = 0 Then Exit Property
    Dim Res As Single
    m_LastStatus = GdipGetImageVerticalResolution(m_hImage, Res)
    If m_LastStatus = 0 Then DpiY = Res
End Property

Public Property Get PixelFormat() As Long
    If m_hImage = 0 Then Exit Property
    Dim PF As Long
    m_LastStatus = GdipGetImagePixelFormat(m_hImage, PF)
    If m_LastStatus = 0 Then PixelFormat = PF
End Property

Public Property Get HasAlpha() As Boolean
    If m_hImage = 0 Then Exit Property
    Dim PF As Long
    PF = Me.PixelFormat
    HasAlpha = CBool((PF And (PixelFormatAlpha Or PixelFormatPAlpha)) <> 0)
End Property

Public Property Get FrameCount() As Long
    If m_hImage = 0 Then Exit Property
    FrameCount = m_FrameCount
End Property

Public Property Get FrameIndex() As Long
    If m_hImage = 0 Then Exit Property
    FrameIndex = m_FrameIndex
End Property

Public Property Let FrameIndex(ByVal Value As Long)
    If m_hImage = 0 Then Err.Raise 380
    If Value < 0 Or Value >= m_FrameCount Then Err.Raise 380
    If m_HasFrameDim = False Then
        m_FrameIndex = 0
        Exit Property
    End If
    m_LastStatus = GdipImageSelectActiveFrame(m_hImage, m_FrameDimGuid(0), Value)
    If m_LastStatus = 0 Then
        m_FrameIndex = Value
    End If
End Property

Public Function FrameDelayMs(ByVal Index As Long) As Long
    If m_hImage = 0 Then Err.Raise 380
    If Index < 0 Or Index >= m_FrameCount Then Err.Raise 380

    Dim PropSize As Long
    If GdipGetPropertyItemSize(m_hImage, PropertyTagFrameDelay, PropSize) <> 0 Then Exit Function
    If PropSize < 16 Then Exit Function

    Dim Buf() As Byte
    ReDim Buf(0 To PropSize - 1) As Byte
    If GdipGetPropertyItem(m_hImage, PropertyTagFrameDelay, PropSize, Buf(0)) <> 0 Then Exit Function

    Dim Item As GpPropertyItem
    CopyMemory Item, Buf(0), 16
    If Item.ValuePtr = 0 Or Item.Length < 4 Then Exit Function
    If Index >= (Item.Length \ 4) Then Exit Function

    Dim TickCentisec As Long
    CopyMemory TickCentisec, ByVal UnsignedAdd(Item.ValuePtr, Index * 4&), 4
    If TickCentisec > 214748364 Then
        FrameDelayMs = 2147483640
    ElseIf TickCentisec > 0 Then
        FrameDelayMs = TickCentisec * 10&
    End If
End Function

Public Function SetResolution(ByVal DpiX As Single, ByVal DpiY As Single) As Boolean
    If m_hImage = 0 Then Exit Function
    If DpiX <= 0! Or DpiY <= 0! Then Err.Raise 380
    m_LastStatus = GdipBitmapSetResolution(m_hImage, DpiX, DpiY)
    SetResolution = CBool(m_LastStatus = 0)
End Function

Public Function LoadFile(ByVal FilePath As String) As Boolean
    Dim Data() As Byte
    If GdpReadFileBytesW(FilePath, Data()) = False Then
        m_LastStatus = 10
        Exit Function
    End If
    LoadFile = Me.LoadBytes(Data())
End Function

Public Function LoadBytes(ByRef Data() As Byte) As Boolean
    If EnsureToken() = False Then
        m_LastStatus = 18
        Exit Function
    End If

    Dim oStream As IUnknown
    If GdpCreateMemoryStreamFromBytes(Data(), oStream) = False Then
        m_LastStatus = 2
        Exit Function
    End If

    Dim pIStream As Long
    pIStream = QueryIStreamPtr(oStream)
    If pIStream = 0 Then
        m_LastStatus = 2
        Exit Function
    End If

    Dim hImg As Long
    m_LastStatus = GdipCreateBitmapFromStream(pIStream, hImg)
    VTableCall vbLong, pIStream, 3&
    If m_LastStatus = 0 And hImg <> 0 Then
        Call SwapImage(hImg, oStream)
        LoadBytes = True
    End If
End Function

Public Function LoadStream(ByVal StreamObj As IUnknown) As Boolean
    If StreamObj Is Nothing Then
        m_LastStatus = 2
        Exit Function
    End If
    If EnsureToken() = False Then
        m_LastStatus = 18
        Exit Function
    End If

    Dim pIStream As Long
    pIStream = QueryIStreamPtr(StreamObj)
    If pIStream = 0 Then
        m_LastStatus = 2
        Exit Function
    End If

    Dim hImg As Long
    m_LastStatus = GdipCreateBitmapFromStream(pIStream, hImg)
    If m_LastStatus <> 0 Or hImg = 0 Then
        Dim OrigPos As ULARGE_INTEGER, ZeroPos As ULARGE_INTEGER
        If StreamSeek(pIStream, 0&, 0&, STREAM_SEEK_CUR, OrigPos) = True Then
            If OrigPos.LowPart <> 0 Or OrigPos.HighPart <> 0 Then
                If StreamSeek(pIStream, 0&, 0&, STREAM_SEEK_SET, ZeroPos) = True Then
                    hImg = 0
                    m_LastStatus = GdipCreateBitmapFromStream(pIStream, hImg)
                    If m_LastStatus <> 0 Or hImg = 0 Then
                        Call StreamSeek(pIStream, OrigPos.LowPart, OrigPos.HighPart, STREAM_SEEK_SET, ZeroPos)
                    End If
                End If
            End If
        End If
    End If

    VTableCall vbLong, pIStream, 3&
    If m_LastStatus = 0 And hImg <> 0 Then
        Call SwapImage(hImg, StreamObj)
        LoadStream = True
    End If
End Function

Public Function LoadRes(ByVal ResID As Variant, Optional ByVal ResType As Variant = "CUSTOM") As Boolean
    Dim Data() As Byte
    On Error Resume Next
    Data() = LoadResData(ResID, ResType)
    If Err.Number <> 0 Then
        m_LastStatus = 10
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    LoadRes = Me.LoadBytes(Data())
End Function

Public Function FromHBitmap(ByVal hBitmap As Long, Optional ByVal hPalette As Long = 0) As Boolean
    If hBitmap = 0 Then
        m_LastStatus = 2
        Exit Function
    End If
    If EnsureToken() = False Then
        m_LastStatus = 18
        Exit Function
    End If

    Dim hImg As Long
    m_LastStatus = GdipCreateBitmapFromHBITMAP(hBitmap, hPalette, hImg)
    If m_LastStatus <> 0 And hPalette <> 0 Then
        hImg = 0
        m_LastStatus = GdipCreateBitmapFromHBITMAP(hBitmap, 0&, hImg)
    End If
    If m_LastStatus = 0 And hImg <> 0 Then
        Call SwapImage(hImg, Nothing)
        FromHBitmap = True
    End If
End Function

Public Function FromHIcon(ByVal hIcon As Long) As Boolean
    If hIcon = 0 Then
        m_LastStatus = 2
        Exit Function
    End If
    If EnsureToken() = False Then
        m_LastStatus = 18
        Exit Function
    End If

    Dim hImg As Long
    m_LastStatus = GdipCreateBitmapFromHICON(hIcon, hImg)
    If m_LastStatus = 0 And hImg <> 0 Then
        Call SwapImage(hImg, Nothing)
        FromHIcon = True
    End If
End Function

Public Function FromPicture(ByVal Pic As IPictureDisp) As Boolean
    If Pic Is Nothing Then
        m_LastStatus = 2
        Exit Function
    End If
    If Pic.Handle = 0 Then
        m_LastStatus = 2
        Exit Function
    End If

    If Pic.Type = vbPicTypeBitmap Then
        FromPicture = Me.FromHBitmap(Pic.Handle, Pic.hPal)
    ElseIf Pic.Type = vbPicTypeIcon Then
        FromPicture = Me.FromHIcon(Pic.Handle)
    Else
        Dim hBmp As Long
        hBmp = BitmapHandleFromPicture(Pic, vbWhite)
        If hBmp <> 0 Then
            FromPicture = Me.FromHBitmap(hBmp, 0&)
            DeleteObject hBmp
        Else
            m_LastStatus = 2
        End If
    End If
End Function

Public Function CreateBlank(ByVal Width As Long, ByVal Height As Long, Optional ByVal FillColorARGB As Long = 0&) As Boolean
    If Width <= 0 Or Height <= 0 Then Err.Raise 380
    If EnsureToken() = False Then Exit Function

    Dim hImg As Long
    m_LastStatus = GdipCreateBitmapFromScan0(Width, Height, 0&, PixelFormat32bppARGB, 0&, hImg)
    If m_LastStatus <> 0 Or hImg = 0 Then Exit Function

    If FillColorARGB <> 0 Then
        Dim hGraphics As Long
        If GdipGetImageGraphicsContext(hImg, hGraphics) = 0 And hGraphics <> 0 Then
            GdipGraphicsClear hGraphics, FillColorARGB
            GdipDeleteGraphics hGraphics
        End If
    End If

    Call SwapImage(hImg, Nothing)
    CreateBlank = True
End Function

Public Function GetPixelARGB(ByVal X As Long, ByVal Y As Long) As Long
    If m_hImage = 0 Then Err.Raise 380
    Dim W As Long, H As Long
    W = Me.Width
    H = Me.Height
    If X < 0 Or X >= W Or Y < 0 Or Y >= H Then Err.Raise 380
    Dim Clr As Long
    m_LastStatus = GdipBitmapGetPixel(m_hImage, X, Y, Clr)
    If m_LastStatus = 0 Then GetPixelARGB = Clr
End Function

Public Function SetPixelARGB(ByVal X As Long, ByVal Y As Long, ByVal ColorARGB As Long) As Boolean
    If m_hImage = 0 Then Err.Raise 380
    Dim W As Long, H As Long
    W = Me.Width
    H = Me.Height
    If X < 0 Or X >= W Or Y < 0 Or Y >= H Then Err.Raise 380
    m_LastStatus = GdipBitmapSetPixel(m_hImage, X, Y, ColorARGB)
    SetPixelARGB = CBool(m_LastStatus = 0)
End Function

Public Function RotateFlip(ByVal Mode As GdpRotateFlipConstants) As Boolean
    If Mode < GdpRotateNoneFlipNone Or Mode > GdpRotate270FlipX Then Err.Raise 380
    If m_hImage = 0 Then Exit Function
    m_LastStatus = GdipImageRotateFlip(m_hImage, CLng(Mode))
    RotateFlip = CBool(m_LastStatus = 0)
End Function

Public Function Clone() As GDIPicture
    If m_hImage = 0 Then
        m_LastStatus = 2
        Exit Function
    End If
    Dim hClone As Long
    m_LastStatus = GdipCloneImage(m_hImage, hClone)
    If m_LastStatus = 0 And hClone <> 0 Then
        Dim NewPic As GDIPicture
        Set NewPic = New GDIPicture
        If NewPic.FHasToken = True Then
            Call NewPic.FAttachHandle(hClone, m_BackingStream)
            If m_FrameIndex > 0 And NewPic.FrameCount > m_FrameIndex Then
                NewPic.FrameIndex = m_FrameIndex
            End If
            Set Clone = NewPic
        Else
            GdipDisposeImage hClone
            m_LastStatus = 18
        End If
    End If
End Function

Public Sub GetScaledSize(ByVal TargetWidth As Long, ByVal TargetHeight As Long, ByRef OutWidth As Long, ByRef OutHeight As Long, Optional ByVal ScaleMode As GdpScaleModeConstants = GdpScaleModeFit)
    Dim SrcW As Long, SrcH As Long
    SrcW = Me.Width
    SrcH = Me.Height
    If SrcW <= 0 Or SrcH <= 0 Then
        OutWidth = 0
        OutHeight = 0
        Exit Sub
    End If
    If TargetWidth <= 0 Then TargetWidth = SrcW
    If TargetHeight <= 0 Then TargetHeight = SrcH

    Dim RatioW As Double, RatioH As Double, Ratio As Double
    Select Case ScaleMode
        Case GdpScaleModeActualSize, GdpScaleModeCenter, GdpScaleModeTile
            OutWidth = SrcW
            OutHeight = SrcH
        Case GdpScaleModeStretch
            OutWidth = TargetWidth
            OutHeight = TargetHeight
        Case GdpScaleModeFit
            RatioW = CDbl(TargetWidth) / CDbl(SrcW)
            RatioH = CDbl(TargetHeight) / CDbl(SrcH)
            If RatioW < RatioH Then Ratio = RatioW Else Ratio = RatioH
            OutWidth = ClampDimLong(CDbl(SrcW) * Ratio)
            OutHeight = ClampDimLong(CDbl(SrcH) * Ratio)
        Case GdpScaleModeFill
            RatioW = CDbl(TargetWidth) / CDbl(SrcW)
            RatioH = CDbl(TargetHeight) / CDbl(SrcH)
            If RatioW > RatioH Then Ratio = RatioW Else Ratio = RatioH
            OutWidth = ClampDimLong(CDbl(SrcW) * Ratio)
            OutHeight = ClampDimLong(CDbl(SrcH) * Ratio)
        Case Else
            Err.Raise 380
    End Select
End Sub

Public Function CreateScaled(ByVal NewWidth As Long, ByVal NewHeight As Long, Optional ByVal PreserveAspectRatio As Boolean = True, Optional ByVal Interpolation As GdpInterpolationConstants = GdpInterpolationHighQualityBicubic) As GDIPicture
    If NewWidth <= 0 Or NewHeight <= 0 Then Err.Raise 380
    If Interpolation < GdpInterpolationDefault Or Interpolation > GdpInterpolationHighQualityBicubic Then Err.Raise 380
    If m_hImage = 0 Then
        m_LastStatus = 2
        Exit Function
    End If
    If EnsureToken() = False Then
        m_LastStatus = 18
        Exit Function
    End If

    Dim SrcW As Long, SrcH As Long, DstW As Long, DstH As Long
    Dim SrcDpiX As Single, SrcDpiY As Single
    SrcW = Me.Width
    SrcH = Me.Height
    If SrcW <= 0 Or SrcH <= 0 Then Exit Function
    SrcDpiX = Me.DpiX
    SrcDpiY = Me.DpiY

    If PreserveAspectRatio = True Then
        Call GetScaledSize(NewWidth, NewHeight, DstW, DstH, GdpScaleModeFit)
    Else
        DstW = NewWidth
        DstH = NewHeight
    End If
    If DstW <= 0 Or DstH <= 0 Then Exit Function

    Dim hScaled As Long
    m_LastStatus = GdipCreateBitmapFromScan0(DstW, DstH, 0&, PixelFormat32bppARGB, 0&, hScaled)
    If m_LastStatus <> 0 Or hScaled = 0 Then Exit Function

    Dim hGraphics As Long, hAttrs As Long
    If GdipGetImageGraphicsContext(hScaled, hGraphics) = 0 And hGraphics <> 0 Then
        GdipSetInterpolationMode hGraphics, CLng(Interpolation)
        If Interpolation = GdpInterpolationNearestNeighbor Then
            GdipSetSmoothingMode hGraphics, SmoothingModeNone
        Else
            GdipSetSmoothingMode hGraphics, SmoothingModeAntiAlias
        End If
        GdipSetPixelOffsetMode hGraphics, PixelOffsetModeHalf

        If Interpolation <> GdpInterpolationNearestNeighbor Then
            If GdipCreateImageAttributes(hAttrs) = 0 And hAttrs <> 0 Then
                GdipSetImageAttributesWrapMode hAttrs, WrapModeTileFlipXY, 0&, 0&
            End If
        End If

        m_LastStatus = GdipDrawImageRectRectI(hGraphics, m_hImage, 0&, 0&, DstW, DstH, 0&, 0&, SrcW, SrcH, UnitPixel, hAttrs, 0&, 0&)
        If hAttrs <> 0 Then GdipDisposeImageAttributes hAttrs
        GdipDeleteGraphics hGraphics
    Else
        m_LastStatus = 1
    End If

    If m_LastStatus = 0 Then
        If SrcDpiX > 0! And SrcDpiY > 0! Then
            GdipBitmapSetResolution hScaled, SrcDpiX, SrcDpiY
        End If
        Dim NewPic As GDIPicture
        Set NewPic = New GDIPicture
        If NewPic.FHasToken = True Then
            Call NewPic.FAttachHandle(hScaled, Nothing)
            Set CreateScaled = NewPic
        Else
            GdipDisposeImage hScaled
            m_LastStatus = 18
        End If
    Else
        GdipDisposeImage hScaled
    End If
End Function

Public Function DrawToDC(ByVal hDC As Long, ByVal DestX As Long, ByVal DestY As Long, Optional ByVal DestWidth As Long = -1, Optional ByVal DestHeight As Long = -1, Optional ByVal ScaleMode As GdpScaleModeConstants = GdpScaleModeFit, Optional ByVal Interpolation As GdpInterpolationConstants = GdpInterpolationHighQualityBicubic, Optional ByVal Opacity As Byte = 255, Optional ByVal SrcX As Long = 0, Optional ByVal SrcY As Long = 0, Optional ByVal SrcWidth As Long = -1, Optional ByVal SrcHeight As Long = -1, Optional ByVal RotationDegrees As Single = 0!) As Boolean
    DrawToDC = DrawCore(hDC, DestX, DestY, DestWidth, DestHeight, ScaleMode, Interpolation, Opacity, SrcX, SrcY, SrcWidth, SrcHeight, RotationDegrees, 1!, 1!)
End Function

Friend Function FDrawToDC(ByVal hDC As Long, ByVal DestX As Long, ByVal DestY As Long, Optional ByVal DestWidth As Long = -1, Optional ByVal DestHeight As Long = -1, Optional ByVal ScaleMode As GdpScaleModeConstants = GdpScaleModeFit, Optional ByVal Interpolation As GdpInterpolationConstants = GdpInterpolationHighQualityBicubic, Optional ByVal Opacity As Byte = 255, Optional ByVal SrcX As Long = 0, Optional ByVal SrcY As Long = 0, Optional ByVal SrcWidth As Long = -1, Optional ByVal SrcHeight As Long = -1, Optional ByVal RotationDegrees As Single = 0!, Optional ByVal DpiScaleX As Single = 1!, Optional ByVal DpiScaleY As Single = 1!) As Boolean
    FDrawToDC = DrawCore(hDC, DestX, DestY, DestWidth, DestHeight, ScaleMode, Interpolation, Opacity, SrcX, SrcY, SrcWidth, SrcHeight, RotationDegrees, DpiScaleX, DpiScaleY)
End Function

Private Function DrawCore(ByVal hDC As Long, ByVal DestX As Long, ByVal DestY As Long, ByVal DestWidth As Long, ByVal DestHeight As Long, ByVal ScaleMode As GdpScaleModeConstants, ByVal Interpolation As GdpInterpolationConstants, ByVal Opacity As Byte, ByVal SrcX As Long, ByVal SrcY As Long, ByVal SrcWidth As Long, ByVal SrcHeight As Long, ByVal RotationDegrees As Single, ByVal DpiScaleX As Single, ByVal DpiScaleY As Single) As Boolean
    If ScaleMode < GdpScaleModeActualSize Or ScaleMode > GdpScaleModeTile Then Err.Raise 380
    If Interpolation < GdpInterpolationDefault Or Interpolation > GdpInterpolationHighQualityBicubic Then Err.Raise 380
    If hDC = 0 Or m_hImage = 0 Then
        m_LastStatus = 2
        Exit Function
    End If
    If Opacity = 0 Then
        m_LastStatus = 0
        DrawCore = True
        Exit Function
    End If

    If DpiScaleX <= 0! Then DpiScaleX = 1!
    If DpiScaleY <= 0! Then DpiScaleY = 1!

    Dim ImgW As Long, ImgH As Long
    ImgW = Me.Width
    ImgH = Me.Height
    If ImgW <= 0 Or ImgH <= 0 Then Exit Function

    If SrcX < 0 Then SrcX = 0
    If SrcY < 0 Then SrcY = 0
    If SrcX >= ImgW Or SrcY >= ImgH Then
        m_LastStatus = 2
        Exit Function
    End If
    If SrcWidth < 0 Or SrcWidth > (ImgW - SrcX) Then SrcWidth = ImgW - SrcX
    If SrcHeight < 0 Or SrcHeight > (ImgH - SrcY) Then SrcHeight = ImgH - SrcY
    If SrcWidth <= 0 Or SrcHeight <= 0 Then
        m_LastStatus = 2
        Exit Function
    End If

    If DestWidth < 0 Then DestWidth = ClampDimLong(CDbl(SrcWidth) * CDbl(DpiScaleX))
    If DestHeight < 0 Then DestHeight = ClampDimLong(CDbl(SrcHeight) * CDbl(DpiScaleY))
    If DestWidth <= 0 Or DestHeight <= 0 Then
        m_LastStatus = 2
        Exit Function
    End If

    Dim hGraphics As Long
    m_LastStatus = GdipCreateFromHDC(hDC, hGraphics)
    If m_LastStatus <> 0 Or hGraphics = 0 Then Exit Function

    GdipSetInterpolationMode hGraphics, CLng(Interpolation)
    If Interpolation = GdpInterpolationNearestNeighbor Then
        GdipSetSmoothingMode hGraphics, SmoothingModeNone
    Else
        GdipSetSmoothingMode hGraphics, SmoothingModeAntiAlias
    End If
    GdipSetPixelOffsetMode hGraphics, PixelOffsetModeHalf

    Dim hAttrs As Long, NeedAttrs As Boolean
    If ScaleMode = GdpScaleModeTile Then
        NeedAttrs = CBool(Opacity < 255)
    Else
        NeedAttrs = CBool(Opacity < 255 Or Interpolation <> GdpInterpolationNearestNeighbor)
    End If
    If NeedAttrs = True Then
        If GdipCreateImageAttributes(hAttrs) = 0 And hAttrs <> 0 Then
            If Opacity < 255 Then
                Dim tMatrix As ColorMatrix
                tMatrix.m(0, 0) = 1!: tMatrix.m(1, 1) = 1!: tMatrix.m(2, 2) = 1!: tMatrix.m(4, 4) = 1!
                tMatrix.m(3, 3) = CSng(Opacity) / 255!
                GdipSetImageAttributesColorMatrix hAttrs, ColorAdjustTypeDefault, 1&, tMatrix, 0&, ColorMatrixFlagsDefault
            End If
            If ScaleMode = GdpScaleModeTile Then
                GdipSetImageAttributesWrapMode hAttrs, WrapModeTile, 0&, 0&
            ElseIf Interpolation <> GdpInterpolationNearestNeighbor Then
                GdipSetImageAttributesWrapMode hAttrs, WrapModeTileFlipXY, 0&, 0&
            End If
        Else
            hAttrs = 0
        End If
    End If

    Dim DrawX As Long, DrawY As Long, DrawW As Long, DrawH As Long
    Dim RatioW As Double, RatioH As Double, Ratio As Double
    Dim NeedClip As Boolean
    Select Case ScaleMode
        Case GdpScaleModeActualSize
            DrawX = DestX: DrawY = DestY
            DrawW = ClampDimLong(CDbl(SrcWidth) * CDbl(DpiScaleX))
            DrawH = ClampDimLong(CDbl(SrcHeight) * CDbl(DpiScaleY))
            NeedClip = True
        Case GdpScaleModeCenter
            DrawW = ClampDimLong(CDbl(SrcWidth) * CDbl(DpiScaleX))
            DrawH = ClampDimLong(CDbl(SrcHeight) * CDbl(DpiScaleY))
            DrawX = DestX + ((DestWidth - DrawW) \ 2)
            DrawY = DestY + ((DestHeight - DrawH) \ 2)
            NeedClip = True
        Case GdpScaleModeFit
            RatioW = CDbl(DestWidth) / CDbl(SrcWidth)
            RatioH = CDbl(DestHeight) / CDbl(SrcHeight)
            If RatioW < RatioH Then Ratio = RatioW Else Ratio = RatioH
            DrawW = ClampDimLong(CDbl(SrcWidth) * Ratio)
            DrawH = ClampDimLong(CDbl(SrcHeight) * Ratio)
            DrawX = DestX + ((DestWidth - DrawW) \ 2)
            DrawY = DestY + ((DestHeight - DrawH) \ 2)
        Case GdpScaleModeFill
            RatioW = CDbl(DestWidth) / CDbl(SrcWidth)
            RatioH = CDbl(DestHeight) / CDbl(SrcHeight)
            If RatioW > RatioH Then Ratio = RatioW Else Ratio = RatioH
            DrawW = ClampDimLong(CDbl(SrcWidth) * Ratio)
            DrawH = ClampDimLong(CDbl(SrcHeight) * Ratio)
            DrawX = DestX + ((DestWidth - DrawW) \ 2)
            DrawY = DestY + ((DestHeight - DrawH) \ 2)
            NeedClip = True
        Case GdpScaleModeStretch
            DrawX = DestX: DrawY = DestY: DrawW = DestWidth: DrawH = DestHeight
        Case GdpScaleModeTile
            NeedClip = True
    End Select
    If RotationDegrees <> 0! Then NeedClip = True

    Dim GfxState As Long
    If NeedClip = True Or RotationDegrees <> 0! Then
        GdipSaveGraphics hGraphics, GfxState
    End If
    If NeedClip = True Then
        GdipSetClipRectI hGraphics, DestX, DestY, DestWidth, DestHeight, CombineModeIntersect
    End If

    If ScaleMode = GdpScaleModeTile Then
        Dim hTex As Long
        m_LastStatus = GdipCreateTextureIAI(m_hImage, hAttrs, SrcX, SrcY, SrcWidth, SrcHeight, hTex)
        If m_LastStatus = 0 And hTex <> 0 Then
            GdipTranslateTextureTransform hTex, CSng(DestX), CSng(DestY), MatrixOrderPrepend
            If RotationDegrees <> 0! Then
                GdipRotateTextureTransform hTex, RotationDegrees, MatrixOrderPrepend
            End If
            If DpiScaleX <> 1! Or DpiScaleY <> 1! Then
                GdipScaleTextureTransform hTex, DpiScaleX, DpiScaleY, MatrixOrderPrepend
            End If
            m_LastStatus = GdipFillRectangleI(hGraphics, hTex, DestX, DestY, DestWidth, DestHeight)
            GdipDeleteBrush hTex
        Else
            Dim StepW As Long, StepH As Long, TX As Long, TY As Long
            StepW = ClampDimLong(CDbl(SrcWidth) * CDbl(DpiScaleX))
            StepH = ClampDimLong(CDbl(SrcHeight) * CDbl(DpiScaleY))
            m_LastStatus = 0
            For TY = DestY To (DestY + DestHeight - 1) Step StepH
                For TX = DestX To (DestX + DestWidth - 1) Step StepW
                    m_LastStatus = GdipDrawImageRectRectI(hGraphics, m_hImage, TX, TY, StepW, StepH, SrcX, SrcY, SrcWidth, SrcHeight, UnitPixel, hAttrs, 0&, 0&)
                    If m_LastStatus <> 0 Then Exit For
                Next TX
                If m_LastStatus <> 0 Then Exit For
            Next TY
        End If
    ElseIf RotationDegrees <> 0! Then
        Dim CX As Single, CY As Single
        CX = CSng(DrawX) + (CSng(DrawW) / 2!)
        CY = CSng(DrawY) + (CSng(DrawH) / 2!)
        GdipTranslateWorldTransform hGraphics, CX, CY, MatrixOrderPrepend
        GdipRotateWorldTransform hGraphics, RotationDegrees, MatrixOrderPrepend
        m_LastStatus = GdipDrawImageRectRect(hGraphics, m_hImage, -(CSng(DrawW) / 2!), -(CSng(DrawH) / 2!), CSng(DrawW), CSng(DrawH), CSng(SrcX), CSng(SrcY), CSng(SrcWidth), CSng(SrcHeight), UnitPixel, hAttrs, 0&, 0&)
    Else
        m_LastStatus = GdipDrawImageRectRectI(hGraphics, m_hImage, DrawX, DrawY, DrawW, DrawH, SrcX, SrcY, SrcWidth, SrcHeight, UnitPixel, hAttrs, 0&, 0&)
    End If

    If NeedClip = True Or RotationDegrees <> 0! Then
        GdipRestoreGraphics hGraphics, GfxState
    End If

    If hAttrs <> 0 Then GdipDisposeImageAttributes hAttrs
    GdipDeleteGraphics hGraphics
    DrawCore = CBool(m_LastStatus = 0)
End Function

Public Function SaveFile(ByVal FilePath As String, Optional ByVal Format As GdpSaveFormatConstants = GdpSaveFormatAuto, Optional ByVal Quality As Long = 90) As Boolean
    If Format < GdpSaveFormatAuto Or Format > GdpSaveFormatGIF Then Err.Raise 380
    If Quality < 0 Or Quality > 100 Then Err.Raise 380
    If m_hImage = 0 Or Len(FilePath) = 0 Then
        m_LastStatus = 2
        Exit Function
    End If

    Dim TargetFormat As GdpSaveFormatConstants
    If Format = GdpSaveFormatAuto Then
        TargetFormat = GdpInferSaveFormat(FilePath)
    Else
        TargetFormat = Format
    End If

    Dim ClsidBytes() As Byte
    If GdpGetEncoderClsid(TargetFormat, ClsidBytes()) = False Then
        m_LastStatus = 8
        Exit Function
    End If

    If TargetFormat = GdpSaveFormatJPEG Then
        Dim Q As Long, tParams As GpEncoderParameters
        Q = Quality
        tParams.Count = 1
        tParams.Parameter.NumberOfValues = 1
        tParams.Parameter.ParamType = 4&
        CLSIDFromString StrPtr(EncoderQualityGuid), tParams.Parameter.ParamGuid(0)
        tParams.Parameter.ValuePtr = VarPtr(Q)
        m_LastStatus = GdipSaveImageToFile(m_hImage, StrPtr(FilePath), ClsidBytes(0), tParams)
    Else
        m_LastStatus = GdipSaveImageToFile(m_hImage, StrPtr(FilePath), ClsidBytes(0), ByVal 0&)
    End If
    SaveFile = CBool(m_LastStatus = 0)
End Function

Public Function SaveBytes(Optional ByVal Format As GdpSaveFormatConstants = GdpSaveFormatPNG, Optional ByVal Quality As Long = 90) As Byte()
    If Format < GdpSaveFormatAuto Or Format > GdpSaveFormatGIF Then Err.Raise 380
    If Quality < 0 Or Quality > 100 Then Err.Raise 380
    If m_hImage = 0 Then
        m_LastStatus = 2
        Exit Function
    End If

    Dim TargetFormat As GdpSaveFormatConstants
    If Format = GdpSaveFormatAuto Then
        TargetFormat = GdpSaveFormatPNG
    Else
        TargetFormat = Format
    End If

    Dim ClsidBytes() As Byte
    If GdpGetEncoderClsid(TargetFormat, ClsidBytes()) = False Then
        m_LastStatus = 8
        Exit Function
    End If

    Dim oStream As IUnknown
    If CreateStreamOnHGlobal(0&, 1&, oStream) <> 0 Then
        m_LastStatus = 2
        Exit Function
    End If
    If oStream Is Nothing Then
        m_LastStatus = 2
        Exit Function
    End If

    Dim pIStream As Long
    pIStream = QueryIStreamPtr(oStream)
    If pIStream = 0 Then
        m_LastStatus = 2
        Exit Function
    End If

    If TargetFormat = GdpSaveFormatJPEG Then
        Dim Q As Long, tParams As GpEncoderParameters
        Q = Quality
        tParams.Count = 1
        tParams.Parameter.NumberOfValues = 1
        tParams.Parameter.ParamType = 4&
        CLSIDFromString StrPtr(EncoderQualityGuid), tParams.Parameter.ParamGuid(0)
        tParams.Parameter.ValuePtr = VarPtr(Q)
        m_LastStatus = GdipSaveImageToStream(m_hImage, pIStream, ClsidBytes(0), tParams)
    Else
        m_LastStatus = GdipSaveImageToStream(m_hImage, pIStream, ClsidBytes(0), ByVal 0&)
    End If

    If m_LastStatus = 0 Then
        Dim tStreamSize As ULARGE_INTEGER, hMem As Long, AllocSize As Long, ExactSize As Long, pMem As Long
        If StreamSeek(pIStream, 0&, 0&, STREAM_SEEK_END, tStreamSize) = True Then
            If tStreamSize.HighPart = 0 And tStreamSize.LowPart > 0 Then
                ExactSize = tStreamSize.LowPart
                If GetHGlobalFromStream(pIStream, hMem) = 0 And hMem <> 0 Then
                    AllocSize = GlobalSize(hMem)
                    If ExactSize > AllocSize And AllocSize > 0 Then ExactSize = AllocSize
                    If ExactSize > 0 And AllocSize >= ExactSize Then
                        Dim OutArr() As Byte
                        ReDim OutArr(0 To ExactSize - 1) As Byte
                        pMem = GlobalLock(hMem)
                        If pMem <> 0 Then
                            CopyMemory OutArr(0), ByVal pMem, ExactSize
                            GlobalUnlock hMem
                            SaveBytes = OutArr
                        End If
                    End If
                End If
            End If
        End If
    End If
    VTableCall vbLong, pIStream, 3&
    Set oStream = Nothing
End Function

Public Function ToHBitmap(Optional ByVal BackColor As OLE_COLOR = vbWhite) As Long
    If m_hImage = 0 Then
        m_LastStatus = 2
        Exit Function
    End If
    Dim hBmp As Long, ARGBBack As Long
    ARGBBack = GdpARGBFromOLEColor(BackColor, 255)
    m_LastStatus = GdipCreateHBITMAPFromBitmap(m_hImage, hBmp, ARGBBack)
    If m_LastStatus = 0 And hBmp <> 0 Then ToHBitmap = hBmp
End Function

Public Function ToHIcon() As Long
    If m_hImage = 0 Then
        m_LastStatus = 2
        Exit Function
    End If
    Dim hIcon As Long
    m_LastStatus = GdipCreateHICONFromBitmap(m_hImage, hIcon)
    If m_LastStatus = 0 And hIcon <> 0 Then ToHIcon = hIcon
End Function

Public Function ToIPictureDisp(Optional ByVal BackColor As OLE_COLOR = vbWhite) As IPictureDisp
    Dim hBmp As Long
    hBmp = Me.ToHBitmap(BackColor)
    If hBmp <> 0 Then
        Set ToIPictureDisp = PictureFromHandle(hBmp, vbPicTypeBitmap)
        If ToIPictureDisp Is Nothing Then DeleteObject hBmp
    End If
End Function

Public Function ToIconPicture() As IPictureDisp
    Dim hIcon As Long
    hIcon = Me.ToHIcon()
    If hIcon <> 0 Then
        Set ToIconPicture = PictureFromHandle(hIcon, vbPicTypeIcon)
        If ToIconPicture Is Nothing Then DestroyIcon hIcon
    End If
End Function
