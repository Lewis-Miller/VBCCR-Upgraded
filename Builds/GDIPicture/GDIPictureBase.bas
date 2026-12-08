Attribute VB_Name = "GDIPictureBase"
Option Explicit

#If False Then
Private GdpScaleModeActualSize, GdpScaleModeFit, GdpScaleModeFill, GdpScaleModeStretch, GdpScaleModeCenter, GdpScaleModeTile
Private GdpInterpolationDefault, GdpInterpolationLowQuality, GdpInterpolationHighQuality, GdpInterpolationBilinear, GdpInterpolationBicubic, GdpInterpolationNearestNeighbor, GdpInterpolationHighQualityBilinear, GdpInterpolationHighQualityBicubic
Private GdpSaveFormatAuto, GdpSaveFormatPNG, GdpSaveFormatJPEG, GdpSaveFormatBMP, GdpSaveFormatTIFF, GdpSaveFormatGIF
Private GdpRotateNoneFlipNone, GdpRotate90FlipNone, GdpRotate180FlipNone, GdpRotate270FlipNone, GdpRotateNoneFlipX, GdpRotate90FlipX, GdpRotate180FlipX, GdpRotate270FlipX, GdpRotateNoneFlipY, GdpRotateNoneFlipXY
#End If

Public Enum GdpScaleModeConstants
    GdpScaleModeActualSize = 0
    GdpScaleModeFit = 1
    GdpScaleModeFill = 2
    GdpScaleModeStretch = 3
    GdpScaleModeCenter = 4
    GdpScaleModeTile = 5
End Enum

Public Enum GdpInterpolationConstants
    GdpInterpolationDefault = 0
    GdpInterpolationLowQuality = 1
    GdpInterpolationHighQuality = 2
    GdpInterpolationBilinear = 3
    GdpInterpolationBicubic = 4
    GdpInterpolationNearestNeighbor = 5
    GdpInterpolationHighQualityBilinear = 6
    GdpInterpolationHighQualityBicubic = 7
End Enum

Public Enum GdpSaveFormatConstants
    GdpSaveFormatAuto = 0
    GdpSaveFormatPNG = 1
    GdpSaveFormatJPEG = 2
    GdpSaveFormatBMP = 3
    GdpSaveFormatTIFF = 4
    GdpSaveFormatGIF = 5
End Enum

Public Enum GdpRotateFlipConstants
    GdpRotateNoneFlipNone = 0
    GdpRotate90FlipNone = 1
    GdpRotate180FlipNone = 2
    GdpRotate270FlipNone = 3
    GdpRotateNoneFlipX = 4
    GdpRotate90FlipX = 5
    GdpRotate180FlipX = 6
    GdpRotate270FlipX = 7
    GdpRotateNoneFlipY = 6
    GdpRotateNoneFlipXY = 2
End Enum

Private Type GdiplusStartupInput
    GdiplusVersion As Long
    DebugEventCallback As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

Private Type GpImageCodecInfo
    Clsid(0 To 15) As Byte
    FormatID(0 To 15) As Byte
    CodecName As Long
    DllName As Long
    FormatDescription As Long
    FilenameExtension As Long
    MimeType As Long
    Flags As Long
    Version As Long
    SigCount As Long
    SigSize As Long
    SigPattern As Long
    SigMask As Long
End Type

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As Long) As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function GetFileSize Lib "kernel32" (ByVal hFile As Long, ByRef lpFileSizeHigh As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, ByRef lpBuffer As Any, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function CreateStreamOnHGlobal Lib "ole32" (ByVal hGlobal As Long, ByVal fDeleteOnRelease As Long, ByRef ppstm As IUnknown) As Long
Private Declare Function GdiplusStartup Lib "gdiplus" (ByRef Token As Long, ByRef InputBuf As GdiplusStartupInput, ByVal OutputBuf As Long) As Long
Private Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal Token As Long)
Private Declare Function GdipGetImageEncodersSize Lib "gdiplus" (ByRef numEncoders As Long, ByRef Size As Long) As Long
Private Declare Function GdipGetImageEncoders Lib "gdiplus" (ByVal numEncoders As Long, ByVal Size As Long, ByRef Encoders As Any) As Long

Private Const GMEM_MOVEABLE As Long = &H2&
Private Const GENERIC_READ As Long = &H80000000
Private Const FILE_SHARE_READ As Long = &H1&
Private Const FILE_SHARE_WRITE As Long = &H2&
Private Const FILE_SHARE_DELETE As Long = &H4&
Private Const OPEN_EXISTING As Long = 3&
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80&
Private Const INVALID_HANDLE_VALUE As Long = (-1&)

Private m_GdipToken As Long
Private m_GdipRefCount As Long

Public Function GdpAcquireToken() As Boolean
    If m_GdipToken = 0 Then
        Dim tSI As GdiplusStartupInput
        tSI.GdiplusVersion = 1
        If GdiplusStartup(m_GdipToken, tSI, 0&) <> 0 Then
            m_GdipToken = 0
            Exit Function
        End If
    End If
    m_GdipRefCount = m_GdipRefCount + 1
    GdpAcquireToken = True
End Function

Public Sub GdpReleaseToken()
    If m_GdipRefCount > 0 Then
        m_GdipRefCount = m_GdipRefCount - 1
        If m_GdipRefCount = 0 And m_GdipToken <> 0 Then
            GdiplusShutdown m_GdipToken
            m_GdipToken = 0
        End If
    End If
End Sub

Public Function GdpIsInitialized() As Boolean
    GdpIsInitialized = CBool(m_GdipToken <> 0)
End Function

Public Function GdpTokenRefCount() As Long
    GdpTokenRefCount = m_GdipRefCount
End Function

Public Function GdpMakeARGB(ByVal Alpha As Byte, ByVal Red As Byte, ByVal Green As Byte, ByVal Blue As Byte) As Long
    Dim A As Long
    A = CLng(Alpha)
    If (A And &H80&) <> 0 Then
        GdpMakeARGB = ((A And &H7F&) * &H1000000) Or &H80000000
    Else
        GdpMakeARGB = A * &H1000000
    End If
    GdpMakeARGB = GdpMakeARGB Or (CLng(Red) * &H10000) Or (CLng(Green) * &H100&) Or CLng(Blue)
End Function

Public Function GdpARGBFromOLEColor(ByVal Color As OLE_COLOR, Optional ByVal Alpha As Byte = 255) As Long
    Dim RGBColor As Long
    RGBColor = WinColor(Color)
    If RGBColor < 0 Then RGBColor = 0
    Dim R As Byte, G As Byte, B As Byte
    R = CByte(RGBColor And &HFF&)
    G = CByte((RGBColor And &HFF00&) \ &H100&)
    B = CByte((RGBColor And &HFF0000) \ &H10000)
    GdpARGBFromOLEColor = GdpMakeARGB(Alpha, R, G, B)
End Function

Public Function GdpInferSaveFormat(ByVal FilePath As String) As GdpSaveFormatConstants
    Dim Pos As Long, LastSlash As Long, AltSlash As Long, Ext As String
    LastSlash = InStrRev(FilePath, "\")
    AltSlash = InStrRev(FilePath, "/")
    If AltSlash > LastSlash Then LastSlash = AltSlash
    Pos = InStrRev(FilePath, ".")
    If Pos > LastSlash And Pos > 0 Then
        Ext = LCase$(Mid$(FilePath, Pos))
    End If
    Select Case Ext
        Case ".jpg", ".jpeg", ".jpe"
            GdpInferSaveFormat = GdpSaveFormatJPEG
        Case ".bmp", ".dib"
            GdpInferSaveFormat = GdpSaveFormatBMP
        Case ".tif", ".tiff"
            GdpInferSaveFormat = GdpSaveFormatTIFF
        Case ".gif"
            GdpInferSaveFormat = GdpSaveFormatGIF
        Case Else
            GdpInferSaveFormat = GdpSaveFormatPNG
    End Select
End Function

Public Function GdpGetEncoderClsid(ByVal Format As GdpSaveFormatConstants, ByRef OutClsidBytes() As Byte) As Boolean
    Erase OutClsidBytes
    Dim TargetMime As String
    Select Case Format
        Case GdpSaveFormatPNG
            TargetMime = "image/png"
        Case GdpSaveFormatJPEG
            TargetMime = "image/jpeg"
        Case GdpSaveFormatBMP
            TargetMime = "image/bmp"
        Case GdpSaveFormatTIFF
            TargetMime = "image/tiff"
        Case GdpSaveFormatGIF
            TargetMime = "image/gif"
        Case Else
            Exit Function
    End Select

    If GdpAcquireToken() = False Then Exit Function

    Dim NumEncoders As Long, BufSize As Long
    If GdipGetImageEncodersSize(NumEncoders, BufSize) = 0 Then
        If NumEncoders > 0 And BufSize > 0 Then
            Dim Buf() As Byte
            ReDim Buf(0 To BufSize - 1) As Byte
            If GdipGetImageEncoders(NumEncoders, BufSize, Buf(0)) = 0 Then
                Dim i As Long, CodecInfo As GpImageCodecInfo, Stride As Long
                Dim MimeLen As Long, MimeStr As String
                Stride = LenB(CodecInfo)
                For i = 0 To NumEncoders - 1
                    If ((i + 1) * Stride) <= BufSize Then
                        CopyMemory CodecInfo, Buf(i * Stride), Stride
                        If CodecInfo.MimeType <> 0 Then
                            MimeLen = lstrlenW(CodecInfo.MimeType)
                            If MimeLen > 0 And MimeLen < 1024 Then
                                MimeStr = String$(MimeLen, vbNullChar)
                                CopyMemory ByVal StrPtr(MimeStr), ByVal CodecInfo.MimeType, MimeLen * 2
                                If StrComp(MimeStr, TargetMime, vbTextCompare) = 0 Then
                                    ReDim OutClsidBytes(0 To 15) As Byte
                                    CopyMemory OutClsidBytes(0), CodecInfo.Clsid(0), 16
                                    GdpGetEncoderClsid = True
                                    Exit For
                                End If
                            End If
                        End If
                    End If
                Next i
            End If
        End If
    End If

    Call GdpReleaseToken
End Function

Public Function GdpCreateMemoryStreamFromBytes(ByRef Data() As Byte, ByRef OutStream As IUnknown) As Boolean
    Set OutStream = Nothing
    Dim LIdx As Long, UIdx As Long, Dim2 As Long, CountDbl As Double, ByteCount As Long
    On Error Resume Next
    Dim2 = LBound(Data, 2)
    If Err.Number = 0 Then
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    LIdx = LBound(Data, 1)
    UIdx = UBound(Data, 1)
    If Err.Number <> 0 Then
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    CountDbl = CDbl(UIdx) - CDbl(LIdx) + 1#
    If CountDbl <= 0# Or CountDbl > 2147483647# Then Exit Function
    ByteCount = CLng(CountDbl)

    Dim hMem As Long, pMem As Long
    hMem = GlobalAlloc(GMEM_MOVEABLE, ByteCount)
    If hMem = 0 Then Exit Function

    pMem = GlobalLock(hMem)
    If pMem = 0 Then
        GlobalFree hMem
        Exit Function
    End If
    CopyMemory ByVal pMem, Data(LIdx), ByteCount
    GlobalUnlock hMem

    If CreateStreamOnHGlobal(hMem, 1&, OutStream) = 0 Then
        If Not OutStream Is Nothing Then
            GdpCreateMemoryStreamFromBytes = True
            Exit Function
        End If
    End If
    GlobalFree hMem
End Function

Public Function GdpReadFileBytesW(ByVal FilePath As String, ByRef OutBytes() As Byte) As Boolean
    Erase OutBytes
    If Len(FilePath) = 0 Then Exit Function
    Dim ExtendedPath As String
    If Left$(FilePath, 4) = "\\?\" Or Len(FilePath) < 248 Then
        ExtendedPath = FilePath
    Else
        Dim NormPath As String
        NormPath = Replace$(FilePath, "/", "\")
        If Left$(NormPath, 2) = "\\" Then
            ExtendedPath = "\\?\UNC\" & Mid$(NormPath, 3)
        ElseIf Mid$(NormPath, 2, 1) = ":" Then
            ExtendedPath = "\\?\" & NormPath
        Else
            ExtendedPath = NormPath
        End If
    End If

    Dim hFile As Long
    hFile = CreateFileW(StrPtr(ExtendedPath), GENERIC_READ, FILE_SHARE_READ Or FILE_SHARE_WRITE Or FILE_SHARE_DELETE, 0&, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0&)
    If hFile = 0 Or hFile = INVALID_HANDLE_VALUE Then Exit Function

    Dim SizeHigh As Long, SizeLow As Long, TotalRead As Long, ChunkRead As Long
    SizeLow = GetFileSize(hFile, SizeHigh)
    If SizeLow > 0 And SizeLow <> (-1&) And SizeHigh = 0 Then
        ReDim OutBytes(0 To SizeLow - 1) As Byte
        TotalRead = 0
        Do While TotalRead < SizeLow
            ChunkRead = 0
            If ReadFile(hFile, OutBytes(TotalRead), SizeLow - TotalRead, ChunkRead, 0&) = 0 Or ChunkRead <= 0 Then
                Erase OutBytes
                CloseHandle hFile
                Exit Function
            End If
            TotalRead = TotalRead + ChunkRead
        Loop
        GdpReadFileBytesW = True
    End If
    CloseHandle hFile
End Function
