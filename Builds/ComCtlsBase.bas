Attribute VB_Name = "ComCtlsBase"
Option Explicit

#If False Then
Private OLEDropModeNone, OLEDropModeManual
Private CCAppearanceFlat, CCAppearance3D
Private CCBorderStyleNone, CCBorderStyleSingle, CCBorderStyleThin, CCBorderStyleSunken, CCBorderStyleRaised
Private CCBackStyleTransparent, CCBackStyleOpaque
Private CCLeftRightAlignmentLeft, CCLeftRightAlignmentRight
Private CCVerticalAlignmentTop, CCVerticalAlignmentCenter, CCVerticalAlignmentBottom
Private CCIMEModeNoControl, CCIMEModeOn, CCIMEModeOff, CCIMEModeDisable, CCIMEModeHiragana, CCIMEModeKatakana, CCIMEModeKatakanaHalf, CCIMEModeAlphaFull, CCIMEModeAlpha, CCIMEModeHangulFull, CCIMEModeHangul
Private CCRightToLeftModeNoControl, CCRightToLeftModeVBAME, CCRightToLeftModeSystemLocale, CCRightToLeftModeUserLocale, CCRightToLeftModeOSLanguage
#End If

Public Enum OLEDropModeConstants
    OLEDropModeNone = vbOLEDropNone
    OLEDropModeManual = vbOLEDropManual
End Enum

Public Enum CCAppearanceConstants
    CCAppearanceFlat = 0
    CCAppearance3D = 1
End Enum

Public Enum CCBorderStyleConstants
    CCBorderStyleNone = 0
    CCBorderStyleSingle = 1
    CCBorderStyleThin = 2
    CCBorderStyleSunken = 3
    CCBorderStyleRaised = 4
End Enum

Public Enum CCBackStyleConstants
    CCBackStyleTransparent = 0
    CCBackStyleOpaque = 1
End Enum

Public Enum CCLeftRightAlignmentConstants
    CCLeftRightAlignmentLeft = 0
    CCLeftRightAlignmentRight = 1
End Enum

Public Enum CCVerticalAlignmentConstants
    CCVerticalAlignmentTop = 0
    CCVerticalAlignmentCenter = 1
    CCVerticalAlignmentBottom = 2
End Enum

Public Enum CCIMEModeConstants
    CCIMEModeNoControl = 0
    CCIMEModeOn = 1
    CCIMEModeOff = 2
    CCIMEModeDisable = 3
    CCIMEModeHiragana = 4
    CCIMEModeKatakana = 5
    CCIMEModeKatakanaHalf = 6
    CCIMEModeAlphaFull = 7
    CCIMEModeAlpha = 8
    CCIMEModeHangulFull = 9
    CCIMEModeHangul = 10
End Enum

Public Enum CCRightToLeftModeConstants
    CCRightToLeftModeNoControl = 0
    CCRightToLeftModeVBAME = 1
    CCRightToLeftModeSystemLocale = 2
    CCRightToLeftModeUserLocale = 3
    CCRightToLeftModeOSLanguage = 4
End Enum

Private Type TINITCOMMONCONTROLSEX
    dwSize As Long
    dwICC As Long
End Type

Private Type DLLVERSIONINFO
    cbSize As Long
    dwMajor As Long
    dwMinor As Long
    dwBuildNumber As Long
    dwPlatformID As Long
End Type

Private Type OSVERSIONINFO
    dwOSVersionInfoSize As Long
    dwMajorVersion As Long
    dwMinorVersion As Long
    dwBuildNumber As Long
    dwPlatformID As Long
    szCSDVersion(0 To ((128 * 2) - 1)) As Byte
End Type

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type TMSG
    hWnd As Long
    Message As Long
    wParam As Long
    lParam As Long
    Time As Long
    PT As POINTAPI
End Type

Private Type TOPENFILENAME
    lStructSize As Long
    hWndOwner As Long
    hInstance As Long
    lpstrFilter As Long
    lpstrCustomFilter As Long
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As Long
    nMaxFile As Long
    lpstrFileTitle As Long
    nMaxFileTitle As Long
    lpstrInitialDir As Long
    lpstrTitle As Long
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As Long
    pvReserved As Long
    dwReserved As Long
    FlagsEx As Long
End Type

Private Type TLOCALESIGNATURE
    lsUsb(0 To 15) As Byte
    lsCsbDefault(0 To 1) As Long
    lsCsbSupported(0 To 1) As Long
End Type

Private Type TOOLINFO
    cbSize As Long
    uFlags As Long
    hWnd As Long
    uId As Long
    RC As RECT
    hInst As Long
    lpszText As Long
    lParam As Long
End Type

Private Type BITMAP
    BMType As Long
    BMWidth As Long
    BMHeight As Long
    BMWidthBytes As Long
    BMPlanes As Integer
    BMBitsPixel As Integer
    BMBits As Long
End Type

Private Type SAFEARRAYBOUND
    cElements As Long
    lLbound As Long
End Type

Private Type SAFEARRAY1D
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As Long
    Bounds As SAFEARRAYBOUND
End Type

Private Type PICTDESC
    cbSizeOfStruct As Long
    PicType As Long
    hImage As Long
    XExt As Long
    YExt As Long
End Type

Private Type CLSID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Const LF_FACESIZE As Long = 32
Private Const DEFAULT_QUALITY As Long = 0
Private Type LOGFONT
    lfHeight As Long
    lfWidth As Long
    lfEscapement As Long
    lfOrientation As Long
    lfWeight As Long
    lfItalic As Byte
    lfUnderline As Byte
    lfStrikeOut As Byte
    lfCharSet As Byte
    lfOutPrecision As Byte
    lfClipPrecision As Byte
    lfQuality As Byte
    lfPitchAndFamily As Byte
    lfFaceName(0 To ((LF_FACESIZE * 2) - 1)) As Byte
End Type

Public Declare Function ComCtlsPtrToShadowObj Lib "msvbvm60.dll" Alias "__vbaObjSetAddref" (ByRef Destination As Any, ByVal lpObject As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function ArrPtr Lib "msvbvm60.dll" Alias "VarPtr" (ByRef Var() As Any) As Long
Private Declare Function lStrLen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As Long) As Long
Private Declare Function lstrcpy Lib "kernel32" Alias "lstrcpyW" (ByVal lpString1 As Long, ByVal lpString2 As Long) As Long
Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As Long) As Long
Private Declare Function InitCommonControlsEx Lib "comctl32" (ByRef ICCEX As TINITCOMMONCONTROLSEX) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function PeekMessage Lib "user32" Alias "PeekMessageW" (ByRef lpMsg As TMSG, ByVal hWnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Function GetKeyboardLayout Lib "user32" (ByVal dwThreadID As Long) As Long
Private Declare Function ImmIsIME Lib "imm32" (ByVal hKL As Long) As Long
Private Declare Function ImmCreateContext Lib "imm32" () As Long
Private Declare Function ImmDestroyContext Lib "imm32" (ByVal hIMC As Long) As Long
Private Declare Function ImmGetContext Lib "imm32" (ByVal hWnd As Long) As Long
Private Declare Function ImmReleaseContext Lib "imm32" (ByVal hWnd As Long, ByVal hIMC As Long) As Long
Private Declare Function ImmSetOpenStatus Lib "imm32" (ByVal hIMC As Long, ByVal fOpen As Long) As Long
Private Declare Function ImmAssociateContext Lib "imm32" (ByVal hWnd As Long, ByVal hIMC As Long) As Long
Private Declare Function ImmGetConversionStatus Lib "imm32" (ByVal hIMC As Long, ByRef lpfdwConversion As Long, ByRef lpfdwSentence As Long) As Long
Private Declare Function ImmSetConversionStatus Lib "imm32" (ByVal hIMC As Long, ByVal lpfdwConversion As Long, ByVal lpfdwSentence As Long) As Long
Private Declare Function InvalidateRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As Any, ByVal bErase As Long) As Long
Private Declare Function GetSystemDefaultLangID Lib "kernel32" () As Integer
Private Declare Function GetUserDefaultLangID Lib "kernel32" () As Integer
Private Declare Function GetUserDefaultUILanguage Lib "kernel32" () As Integer
Private Declare Function GetLocaleInfo Lib "kernel32" Alias "GetLocaleInfoW" (ByVal LCID As Long, ByVal LCType As Long, ByVal lpLCData As Long, ByVal cchData As Long) As Long
Private Declare Function DllGetVersion Lib "comctl32" (ByRef pdvi As DLLVERSIONINFO) As Long
Private Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExW" (ByRef lpVersionInfo As OSVERSIONINFO) As Long
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" (ByVal lpLibFileName As Long) As Long
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal CX As Long, ByVal CY As Long, ByVal wFlags As Long) As Long
Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef pOpenFileName As TOPENFILENAME) As Long
Private Declare Function GetSaveFileNameW Lib "comdlg32.dll" (ByRef pOpenFileName As TOPENFILENAME) As Long
Private Declare Function OpenClipboard Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function CloseClipboard Lib "user32" () As Long
Private Declare Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
Private Declare Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare Function GetObjectAPI Lib "gdi32" Alias "GetObjectW" (ByVal hObject As Long, ByVal nCount As Long, ByRef lpObject As Any) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function GdiAlphaBlend Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal XSrc As Long, ByVal YSrc As Long, ByVal nWidthSrc As Long, ByVal nHeightSrc As Long, ByVal BlendFunc As Long) As Long
Private Declare Function DrawIconEx Lib "user32" (ByVal hDC As Long, ByVal XLeft As Long, ByVal YTop As Long, ByVal hIcon As Long, ByVal CXWidth As Long, ByVal CYWidth As Long, ByVal istepIfAniCur As Long, ByVal hbrFlickerFreeDraw As Long, ByVal diFlags As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, ByRef lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function MulDiv Lib "kernel32" (ByVal nNumber As Long, ByVal nNumerator As Long, ByVal nDenominator As Long) As Long
Private Declare Function CreateFontIndirect Lib "gdi32" Alias "CreateFontIndirectW" (ByRef lpLogFont As LOGFONT) As Long
Private Declare Function OleTranslateColor Lib "oleaut32" (ByVal Color As Long, ByVal hPal As Long, ByRef rgbResult As Long) As Long
Private Declare Function OleLoadPicturePath Lib "oleaut32" (ByVal lpszPath As Long, ByVal pUnkCaller As Long, ByVal dwReserved As Long, ByVal ClrReserved As OLE_COLOR, ByRef riid As CLSID, ByRef pIPicture As IPicture) As Long
Private Declare Function OleCreatePictureIndirect Lib "olepro32" (ByRef pPictDesc As PICTDESC, ByRef riid As Any, ByVal fPictureOwnsHandle As Long, ByRef pIPicture As IPicture) As Long
Private Declare Function SetWindowTheme Lib "uxtheme" (ByVal hWnd As Long, ByVal pszSubAppName As Long, ByVal pszSubIdList As Long) As Long
Private Declare Function GetWindowTheme Lib "uxtheme" (ByVal hWnd As Long) As Long
Private Declare Function IsAppThemed Lib "uxtheme" () As Long
Private Declare Function IsThemeActive Lib "uxtheme" () As Long
Private Declare Function GetThemeAppProperties Lib "uxtheme" () As Long

Private Const GWL_STYLE As Long = (-16)
Private Const GWL_EXSTYLE As Long = (-20)
Private Const WM_USER As Long = &H400
Private Const S_OK As Long = &H0
Private Const STAP_ALLOW_CONTROLS As Long = &H2
Private Const OFN_OVERWRITEPROMPT As Long = &H2
Private Const OFN_HIDEREADONLY As Long = &H4
Private Const OFN_ALLOWMULTISELECT As Long = &H200
Private Const OFN_PATHMUSTEXIST As Long = &H800
Private Const OFN_FILEMUSTEXIST As Long = &H1000
Private Const OFN_NOREADONLYRETURN As Long = &H8000&
Private Const OFN_EXPLORER As Long = &H80000
Private ShellModHandle As Long, ShellModCount As Long

Public Sub ComCtlsLoadShellMod()
    If (ShellModHandle Or ShellModCount) = 0 Then ShellModHandle = LoadLibrary(StrPtr("Shell32.dll"))
    ShellModCount = ShellModCount + 1
End Sub

Public Sub ComCtlsReleaseShellMod()
    If ShellModCount > 0 Then
        ShellModCount = ShellModCount - 1
        If ShellModCount = 0 And ShellModHandle <> 0 Then
            FreeLibrary ShellModHandle
            ShellModHandle = 0
        End If
    End If
End Sub

Public Sub ComCtlsInitCC(ByVal ICC As Long)
    Dim ICCEX As TINITCOMMONCONTROLSEX
    With ICCEX
        .dwSize = LenB(ICCEX)
        .dwICC = ICC
    End With
    InitCommonControlsEx ICCEX
End Sub

Public Sub ComCtlsShowAllUIStates(ByVal hWnd As Long)
    If hWnd = 0 Then Exit Sub
    Const WM_UPDATEUISTATE As Long = &H128
    Const UIS_CLEAR As Long = 2, UISF_HIDEFOCUS As Long = &H1, UISF_HIDEACCEL As Long = &H2
    SendMessage hWnd, WM_UPDATEUISTATE, MakeDWord(UIS_CLEAR, UISF_HIDEFOCUS Or UISF_HIDEACCEL), ByVal 0&
End Sub

Public Sub ComCtlsInitBorderStyle(ByRef dwStyle As Long, ByRef dwExStyle As Long, ByVal Value As CCBorderStyleConstants)
    Const WS_BORDER As Long = &H800000, WS_DLGFRAME As Long = &H400000
    Const WS_EX_CLIENTEDGE As Long = &H200, WS_EX_STATICEDGE As Long = &H20000, WS_EX_WINDOWEDGE As Long = &H100
    Select Case Value
        Case CCBorderStyleSingle
            dwStyle = dwStyle Or WS_BORDER
        Case CCBorderStyleThin
            dwExStyle = dwExStyle Or WS_EX_STATICEDGE
        Case CCBorderStyleSunken
            dwExStyle = dwExStyle Or WS_EX_CLIENTEDGE
        Case CCBorderStyleRaised
            dwExStyle = dwExStyle Or WS_EX_WINDOWEDGE
            dwStyle = dwStyle Or WS_DLGFRAME
    End Select
End Sub

Public Sub ComCtlsChangeBorderStyle(ByVal hWnd As Long, ByVal Value As CCBorderStyleConstants)
    If hWnd = 0 Then Exit Sub
    Const WS_BORDER As Long = &H800000, WS_DLGFRAME As Long = &H400000
    Const WS_EX_CLIENTEDGE As Long = &H200, WS_EX_STATICEDGE As Long = &H20000, WS_EX_WINDOWEDGE As Long = &H100
    Dim dwStyle As Long, dwExStyle As Long
    dwStyle = GetWindowLong(hWnd, GWL_STYLE)
    dwExStyle = GetWindowLong(hWnd, GWL_EXSTYLE)
    If (dwStyle And WS_BORDER) = WS_BORDER Then dwStyle = dwStyle And Not WS_BORDER
    If (dwStyle And WS_DLGFRAME) = WS_DLGFRAME Then dwStyle = dwStyle And Not WS_DLGFRAME
    If (dwExStyle And WS_EX_STATICEDGE) = WS_EX_STATICEDGE Then dwExStyle = dwExStyle And Not WS_EX_STATICEDGE
    If (dwExStyle And WS_EX_CLIENTEDGE) = WS_EX_CLIENTEDGE Then dwExStyle = dwExStyle And Not WS_EX_CLIENTEDGE
    If (dwExStyle And WS_EX_WINDOWEDGE) = WS_EX_WINDOWEDGE Then dwExStyle = dwExStyle And Not WS_EX_WINDOWEDGE
    Call ComCtlsInitBorderStyle(dwStyle, dwExStyle, Value)
    SetWindowLong hWnd, GWL_STYLE, dwStyle
    SetWindowLong hWnd, GWL_EXSTYLE, dwExStyle
    Call ComCtlsFrameChanged(hWnd)
End Sub

Public Sub ComCtlsFrameChanged(ByVal hWnd As Long)
    If hWnd = 0 Then Exit Sub
    Const SWP_FRAMECHANGED As Long = &H20, SWP_NOMOVE As Long = &H2, SWP_NOOWNERZORDER As Long = &H200, SWP_NOSIZE As Long = &H1, SWP_NOZORDER As Long = &H4
    SetWindowPos hWnd, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOOWNERZORDER Or SWP_NOZORDER Or SWP_FRAMECHANGED
End Sub

Public Sub ComCtlsInitToolTip(ByVal hWnd As Long)
    If hWnd = 0 Then Exit Sub
    Const WS_EX_TOPMOST As Long = &H8, HWND_TOPMOST As Long = (-1)
    Const SWP_NOMOVE As Long = &H2, SWP_NOSIZE As Long = &H1, SWP_NOACTIVATE As Long = &H10
    If Not (GetWindowLong(hWnd, GWL_EXSTYLE) And WS_EX_TOPMOST) = WS_EX_TOPMOST Then SetWindowPos hWnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOACTIVATE
    Const TTM_SETMAXTIPWIDTH As Long = (WM_USER + 24)
    SendMessage hWnd, TTM_SETMAXTIPWIDTH, 0, ByVal &H7FFF&
End Sub

Public Sub ComCtlsCreateIMC(ByVal hWnd As Long, ByRef hIMC As Long)
    If hWnd = 0 Then Exit Sub
    If hIMC = 0 Then
        hIMC = ImmCreateContext()
        If hIMC <> 0 Then ImmAssociateContext hWnd, hIMC
    End If
End Sub

Public Sub ComCtlsDestroyIMC(ByVal hWnd As Long, ByRef hIMC As Long)
    If hIMC <> 0 Then
        If hWnd <> 0 Then ImmAssociateContext hWnd, 0
        ImmDestroyContext hIMC
        hIMC = 0
    End If
End Sub

Public Sub ComCtlsSetIMEMode(ByVal hWnd As Long, ByVal hIMCOrig As Long, ByVal Value As CCIMEModeConstants)
    If hWnd = 0 Then Exit Sub
    Const IME_CMODE_ALPHANUMERIC As Long = &H0, IME_CMODE_NATIVE As Long = &H1, IME_CMODE_KATAKANA As Long = &H2, IME_CMODE_FULLSHAPE As Long = &H8
    Dim hKL As Long
    hKL = GetKeyboardLayout(0)
    If ImmIsIME(hKL) = 0 Or hIMCOrig = 0 Then Exit Sub
    Dim hIMC As Long
    hIMC = ImmGetContext(hWnd)
    If Value = CCIMEModeDisable Then
        If hIMC <> 0 Then
            ImmReleaseContext hWnd, hIMC
            ImmAssociateContext hWnd, 0
        End If
    Else
        If hIMC = 0 Then
            ImmAssociateContext hWnd, hIMCOrig
            hIMC = ImmGetContext(hWnd)
        End If
        If hIMC <> 0 Then
            If Value <> CCIMEModeNoControl Then
                Dim dwConversion As Long, dwSentence As Long
                ImmGetConversionStatus hIMC, dwConversion, dwSentence
                Select Case Value
                    Case CCIMEModeOn
                        ImmSetOpenStatus hIMC, 1
                    Case CCIMEModeOff
                        ImmSetOpenStatus hIMC, 0
                    Case CCIMEModeHiragana
                        ImmSetOpenStatus hIMC, 1
                        If Not (dwConversion And IME_CMODE_NATIVE) = IME_CMODE_NATIVE Then dwConversion = dwConversion Or IME_CMODE_NATIVE
                        If Not (dwConversion And IME_CMODE_FULLSHAPE) = IME_CMODE_FULLSHAPE Then dwConversion = dwConversion Or IME_CMODE_FULLSHAPE
                        If (dwConversion And IME_CMODE_KATAKANA) = IME_CMODE_KATAKANA Then dwConversion = dwConversion And Not IME_CMODE_KATAKANA
                    Case CCIMEModeKatakana
                        ImmSetOpenStatus hIMC, 1
                        If Not (dwConversion And IME_CMODE_NATIVE) = IME_CMODE_NATIVE Then dwConversion = dwConversion Or IME_CMODE_NATIVE
                        If Not (dwConversion And IME_CMODE_KATAKANA) = IME_CMODE_KATAKANA Then dwConversion = dwConversion Or IME_CMODE_KATAKANA
                        If Not (dwConversion And IME_CMODE_FULLSHAPE) = IME_CMODE_FULLSHAPE Then dwConversion = dwConversion Or IME_CMODE_FULLSHAPE
                    Case CCIMEModeKatakanaHalf
                        ImmSetOpenStatus hIMC, 1
                        If Not (dwConversion And IME_CMODE_NATIVE) = IME_CMODE_NATIVE Then dwConversion = dwConversion Or IME_CMODE_NATIVE
                        If Not (dwConversion And IME_CMODE_KATAKANA) = IME_CMODE_KATAKANA Then dwConversion = dwConversion Or IME_CMODE_KATAKANA
                        If (dwConversion And IME_CMODE_FULLSHAPE) = IME_CMODE_FULLSHAPE Then dwConversion = dwConversion And Not IME_CMODE_FULLSHAPE
                    Case CCIMEModeAlphaFull
                        ImmSetOpenStatus hIMC, 1
                        If Not (dwConversion And IME_CMODE_FULLSHAPE) = IME_CMODE_FULLSHAPE Then dwConversion = dwConversion Or IME_CMODE_FULLSHAPE
                        If (dwConversion And IME_CMODE_NATIVE) = IME_CMODE_NATIVE Then dwConversion = dwConversion And Not IME_CMODE_NATIVE
                        If (dwConversion And IME_CMODE_KATAKANA) = IME_CMODE_KATAKANA Then dwConversion = dwConversion And Not IME_CMODE_KATAKANA
                    Case CCIMEModeAlpha
                        ImmSetOpenStatus hIMC, 1
                        If Not (dwConversion And IME_CMODE_ALPHANUMERIC) = IME_CMODE_ALPHANUMERIC Then dwConversion = dwConversion Or IME_CMODE_ALPHANUMERIC
                        If (dwConversion And IME_CMODE_NATIVE) = IME_CMODE_NATIVE Then dwConversion = dwConversion And Not IME_CMODE_NATIVE
                        If (dwConversion And IME_CMODE_KATAKANA) = IME_CMODE_KATAKANA Then dwConversion = dwConversion And Not IME_CMODE_KATAKANA
                        If (dwConversion And IME_CMODE_FULLSHAPE) = IME_CMODE_FULLSHAPE Then dwConversion = dwConversion And Not IME_CMODE_FULLSHAPE
                    Case CCIMEModeHangulFull
                        ImmSetOpenStatus hIMC, 1
                        If Not (dwConversion And IME_CMODE_NATIVE) = IME_CMODE_NATIVE Then dwConversion = dwConversion Or IME_CMODE_NATIVE
                        If Not (dwConversion And IME_CMODE_FULLSHAPE) = IME_CMODE_FULLSHAPE Then dwConversion = dwConversion Or IME_CMODE_FULLSHAPE
                    Case CCIMEModeHangul
                        ImmSetOpenStatus hIMC, 1
                        If Not (dwConversion And IME_CMODE_NATIVE) = IME_CMODE_NATIVE Then dwConversion = dwConversion Or IME_CMODE_NATIVE
                        If (dwConversion And IME_CMODE_FULLSHAPE) = IME_CMODE_FULLSHAPE Then dwConversion = dwConversion And Not IME_CMODE_FULLSHAPE
                End Select
                ImmSetConversionStatus hIMC, dwConversion, dwSentence
            End If
            ImmReleaseContext hWnd, hIMC
        End If
    End If
End Sub

Public Sub ComCtlsCheckRightToLeft(ByRef Value As Boolean, ByVal UserControlValue As Boolean, ByVal ModeValue As CCRightToLeftModeConstants)
    If Value = False Then Exit Sub
    Select Case ModeValue
        Case CCRightToLeftModeNoControl
        Case CCRightToLeftModeVBAME
            Value = UserControlValue
        Case CCRightToLeftModeSystemLocale, CCRightToLeftModeUserLocale, CCRightToLeftModeOSLanguage
            Const LOCALE_FONTSIGNATURE As Long = &H58, SORT_DEFAULT As Long = &H0
            Dim LangID As Integer, LCID As Long, LocaleSig As TLOCALESIGNATURE
            Select Case ModeValue
                Case CCRightToLeftModeSystemLocale
                    LangID = GetSystemDefaultLangID()
                Case CCRightToLeftModeUserLocale
                    LangID = GetUserDefaultLangID()
                Case CCRightToLeftModeOSLanguage
                    LangID = GetUserDefaultUILanguage()
            End Select
            LCID = (SORT_DEFAULT * &H10000) Or LangID
            If GetLocaleInfo(LCID, LOCALE_FONTSIGNATURE, VarPtr(LocaleSig), (LenB(LocaleSig) / 2)) <> 0 Then
                ' Unicode subset bitfield 0 to 127. Bit 123 = Layout progress, horizontal from right to left
                Value = CBool((LocaleSig.lsUsb(15) And (2 ^ (4 - 1))) <> 0)
            End If
    End Select
End Sub

Public Sub ComCtlsSetRightToLeft(ByVal hWnd As Long, ByVal dwMask As Long)
    If hWnd = 0 Then Exit Sub
    Const WS_EX_LAYOUTRTL As Long = &H400000, WS_EX_RTLREADING As Long = &H2000, WS_EX_RIGHT As Long = &H1000, WS_EX_LEFTSCROLLBAR As Long = &H4000
    ' WS_EX_LAYOUTRTL will take care of both layout and reading order with the single flag and mirrors the window.
    Dim dwExStyle As Long
    dwExStyle = GetWindowLong(hWnd, GWL_EXSTYLE)
    If (dwExStyle And WS_EX_LAYOUTRTL) = WS_EX_LAYOUTRTL Then dwExStyle = dwExStyle And Not WS_EX_LAYOUTRTL
    If (dwExStyle And WS_EX_RTLREADING) = WS_EX_RTLREADING Then dwExStyle = dwExStyle And Not WS_EX_RTLREADING
    If (dwExStyle And WS_EX_RIGHT) = WS_EX_RIGHT Then dwExStyle = dwExStyle And Not WS_EX_RIGHT
    If (dwExStyle And WS_EX_LEFTSCROLLBAR) = WS_EX_LEFTSCROLLBAR Then dwExStyle = dwExStyle And Not WS_EX_LEFTSCROLLBAR
    If (dwMask And WS_EX_LAYOUTRTL) = WS_EX_LAYOUTRTL Then dwExStyle = dwExStyle Or WS_EX_LAYOUTRTL
    If (dwMask And WS_EX_RTLREADING) = WS_EX_RTLREADING Then dwExStyle = dwExStyle Or WS_EX_RTLREADING
    If (dwMask And WS_EX_RIGHT) = WS_EX_RIGHT Then dwExStyle = dwExStyle Or WS_EX_RIGHT
    If (dwMask And WS_EX_LEFTSCROLLBAR) = WS_EX_LEFTSCROLLBAR Then dwExStyle = dwExStyle Or WS_EX_LEFTSCROLLBAR
    Const WS_POPUP As Long = &H80000000
    If (GetWindowLong(hWnd, GWL_STYLE) And WS_POPUP) = 0 Then
        SetWindowLong hWnd, GWL_EXSTYLE, dwExStyle
        InvalidateRect hWnd, ByVal 0&, 1
        Call ComCtlsFrameChanged(hWnd)
    Else
        ' ToolTip control supports only the WS_EX_LAYOUTRTL flag.
        ' Set TTF_RTLREADING flag when dwMask contains WS_EX_RTLREADING, though WS_EX_RTLREADING will not be actually set.
        If (dwExStyle And WS_EX_RTLREADING) = WS_EX_RTLREADING Then dwExStyle = dwExStyle And Not WS_EX_RTLREADING
        If (dwExStyle And WS_EX_RIGHT) = WS_EX_RIGHT Then dwExStyle = dwExStyle And Not WS_EX_RIGHT
        If (dwExStyle And WS_EX_LEFTSCROLLBAR) = WS_EX_LEFTSCROLLBAR Then dwExStyle = dwExStyle And Not WS_EX_LEFTSCROLLBAR
        SetWindowLong hWnd, GWL_EXSTYLE, dwExStyle
        Const TTM_SETTOOLINFOA As Long = (WM_USER + 9)
        Const TTM_SETTOOLINFOW As Long = (WM_USER + 54)
        Const TTM_SETTOOLINFO As Long = TTM_SETTOOLINFOW
        Const TTM_GETTOOLCOUNT As Long = (WM_USER + 13)
        Const TTM_ENUMTOOLSA As Long = (WM_USER + 14)
        Const TTM_ENUMTOOLSW As Long = (WM_USER + 58)
        Const TTM_ENUMTOOLS As Long = TTM_ENUMTOOLSW
        Const TTM_UPDATE As Long = (WM_USER + 29)
        Const TTF_RTLREADING As Long = &H4
        Dim i As Long, TI As TOOLINFO, Buffer As String
        With TI
            .cbSize = LenB(TI)
            Buffer = String(80, vbNullChar)
            .lpszText = StrPtr(Buffer)
            For i = 1 To SendMessage(hWnd, TTM_GETTOOLCOUNT, 0, ByVal 0&)
                If SendMessage(hWnd, TTM_ENUMTOOLS, i - 1, ByVal VarPtr(TI)) <> 0 Then
                    If (dwMask And WS_EX_LAYOUTRTL) = WS_EX_LAYOUTRTL Or (dwMask And WS_EX_RTLREADING) = 0 Then
                        If (.uFlags And TTF_RTLREADING) = TTF_RTLREADING Then .uFlags = .uFlags And Not TTF_RTLREADING
                    Else
                        If (.uFlags And TTF_RTLREADING) = 0 Then .uFlags = .uFlags Or TTF_RTLREADING
                    End If
                    SendMessage hWnd, TTM_SETTOOLINFO, 0, ByVal VarPtr(TI)
                    SendMessage hWnd, TTM_UPDATE, 0, ByVal 0&
                End If
            Next i
        End With
    End If
End Sub

Public Sub ComCtlsIPPBSetDisplayStringMousePointer(ByVal MousePointer As Integer, ByRef DisplayName As String)
    Select Case MousePointer
        Case 0: DisplayName = "0 - Default"
        Case 1: DisplayName = "1 - Arrow"
        Case 2: DisplayName = "2 - Cross"
        Case 3: DisplayName = "3 - I-Beam"
        Case 4: DisplayName = "4 - Hand"
        Case 5: DisplayName = "5 - Size"
        Case 6: DisplayName = "6 - Size NE SW"
        Case 7: DisplayName = "7 - Size N S"
        Case 8: DisplayName = "8 - Size NW SE"
        Case 9: DisplayName = "9 - Size W E"
        Case 10: DisplayName = "10 - Up Arrow"
        Case 11: DisplayName = "11 - Hourglass"
        Case 12: DisplayName = "12 - No Drop"
        Case 13: DisplayName = "13 - Arrow and Hourglass"
        Case 14: DisplayName = "14 - Arrow and Question"
        Case 15: DisplayName = "15 - Size All"
        Case 16: DisplayName = "16 - Arrow and CD"
        Case 99: DisplayName = "99 - Custom"
    End Select
End Sub

Public Sub ComCtlsIPPBSetPredefinedStringsMousePointer(ByRef StringsOut() As String, ByRef CookiesOut() As Long)
    ReDim StringsOut(0 To (17 + 1)) As String
    ReDim CookiesOut(0 To (17 + 1)) As Long
    StringsOut(0) = "0 - Default": CookiesOut(0) = 0
    StringsOut(1) = "1 - Arrow": CookiesOut(1) = 1
    StringsOut(2) = "2 - Cross": CookiesOut(2) = 2
    StringsOut(3) = "3 - I-Beam": CookiesOut(3) = 3
    StringsOut(4) = "4 - Hand": CookiesOut(4) = 4
    StringsOut(5) = "5 - Size": CookiesOut(5) = 5
    StringsOut(6) = "6 - Size NE SW": CookiesOut(6) = 6
    StringsOut(7) = "7 - Size N S": CookiesOut(7) = 7
    StringsOut(8) = "8 - Size NW SE": CookiesOut(8) = 8
    StringsOut(9) = "9 - Size W E": CookiesOut(9) = 9
    StringsOut(10) = "10 - Up Arrow": CookiesOut(10) = 10
    StringsOut(11) = "11 - Hourglass": CookiesOut(11) = 11
    StringsOut(12) = "12 - No Drop": CookiesOut(12) = 12
    StringsOut(13) = "13 - Arrow and Hourglass": CookiesOut(13) = 13
    StringsOut(14) = "14 - Arrow and Question": CookiesOut(14) = 14
    StringsOut(15) = "15 - Size All": CookiesOut(15) = 15
    StringsOut(16) = "16 - Arrow and CD": CookiesOut(16) = 16
    StringsOut(17) = "99 - Custom": CookiesOut(17) = 99
End Sub

Public Sub ComCtlsIPPBSetPredefinedStringsImageList(ByRef StringsOut() As String, ByRef CookiesOut() As Long, ByRef ControlsEnum As VBRUN.ParentControls, ByRef ImageListArray() As String)
    If ControlsEnum Is Nothing Then Exit Sub
    Dim ControlEnum As Object, PropUBound As Long
    PropUBound = UBound(StringsOut())
    ReDim Preserve StringsOut(PropUBound + 1) As String
    ReDim Preserve CookiesOut(PropUBound + 1) As Long
    StringsOut(PropUBound) = "(None)"
    CookiesOut(PropUBound) = PropUBound
    For Each ControlEnum In ControlsEnum
        If TypeName(ControlEnum) = "ImageList" Then
            PropUBound = UBound(StringsOut())
            ReDim Preserve StringsOut(PropUBound + 1) As String
            ReDim Preserve CookiesOut(PropUBound + 1) As Long
            StringsOut(PropUBound) = ProperControlName(ControlEnum)
            CookiesOut(PropUBound) = PropUBound
        End If
    Next ControlEnum
    PropUBound = UBound(StringsOut())
    ReDim ImageListArray(0 To PropUBound) As String
    Dim i As Long
    For i = 0 To PropUBound
        ImageListArray(i) = StringsOut(i)
    Next i
End Sub

Public Sub ComCtlsPPInitComboMousePointer(ByVal ComboBox As Object)
    If ComboBox Is Nothing Then Exit Sub
    With ComboBox
        .AddItem "0 - Default"
        .ItemData(.NewIndex) = 0
        .AddItem "1 - Arrow"
        .ItemData(.NewIndex) = 1
        .AddItem "2 - Cross"
        .ItemData(.NewIndex) = 2
        .AddItem "3 - I-Beam"
        .ItemData(.NewIndex) = 3
        .AddItem "4 - Hand"
        .ItemData(.NewIndex) = 4
        .AddItem "5 - Size"
        .ItemData(.NewIndex) = 5
        .AddItem "6 - Size NE SW"
        .ItemData(.NewIndex) = 6
        .AddItem "7 - Size N S"
        .ItemData(.NewIndex) = 7
        .AddItem "8 - Size NW SE"
        .ItemData(.NewIndex) = 8
        .AddItem "9 - Size W E"
        .ItemData(.NewIndex) = 9
        .AddItem "10 - Up Arrow"
        .ItemData(.NewIndex) = 10
        .AddItem "11 - Hourglass"
        .ItemData(.NewIndex) = 11
        .AddItem "12 - No Drop"
        .ItemData(.NewIndex) = 12
        .AddItem "13 - Arrow and Hourglass"
        .ItemData(.NewIndex) = 13
        .AddItem "14 - Arrow and Question"
        .ItemData(.NewIndex) = 14
        .AddItem "15 - Size All"
        .ItemData(.NewIndex) = 15
        .AddItem "16 - Arrow and CD"
        .ItemData(.NewIndex) = 16
        .AddItem "99 - Custom"
        .ItemData(.NewIndex) = 99
    End With
End Sub

Public Sub ComCtlsPPInitComboIMEMode(ByVal ComboBox As Object)
    If ComboBox Is Nothing Then Exit Sub
    With ComboBox
        .AddItem CCIMEModeNoControl & " - NoControl"
        .ItemData(.NewIndex) = CCIMEModeNoControl
        .AddItem CCIMEModeOn & " - On"
        .ItemData(.NewIndex) = CCIMEModeOn
        .AddItem CCIMEModeOff & " - Off"
        .ItemData(.NewIndex) = CCIMEModeOff
        .AddItem CCIMEModeDisable & " - Disable"
        .ItemData(.NewIndex) = CCIMEModeDisable
        .AddItem CCIMEModeHiragana & " - Hiragana"
        .ItemData(.NewIndex) = CCIMEModeHiragana
        .AddItem CCIMEModeKatakana & " - Katakana"
        .ItemData(.NewIndex) = CCIMEModeKatakana
        .AddItem CCIMEModeKatakanaHalf & " - KatakanaHalf"
        .ItemData(.NewIndex) = CCIMEModeKatakanaHalf
        .AddItem CCIMEModeAlphaFull & " - AlphaFull"
        .ItemData(.NewIndex) = CCIMEModeAlphaFull
        .AddItem CCIMEModeAlpha & " - Alpha"
        .ItemData(.NewIndex) = CCIMEModeAlpha
        .AddItem CCIMEModeHangulFull & " - HangulFull"
        .ItemData(.NewIndex) = CCIMEModeHangulFull
        .AddItem CCIMEModeHangul & " - Hangul"
        .ItemData(.NewIndex) = CCIMEModeHangul
    End With
End Sub

Public Sub ComCtlsPPKeyPressOnlyNumeric(ByRef KeyAscii As Integer)
    If KeyAscii < 48 Or KeyAscii > 57 Then If KeyAscii <> 8 Then KeyAscii = 0
End Sub

Public Function ComCtlsPeekCharCode(ByVal hWnd As Long) As Long
    If hWnd = 0 Then Exit Function
    Dim Msg As TMSG
    Const PM_NOREMOVE As Long = &H0, WM_CHAR As Long = &H102
    If PeekMessage(Msg, hWnd, WM_CHAR, WM_CHAR, PM_NOREMOVE) <> 0 Then ComCtlsPeekCharCode = Msg.wParam
End Function

Public Function ComCtlsSupportLevel() As Integer
    Static Done As Boolean, Value As Integer
    If Done = False Then
        Dim Version As DLLVERSIONINFO
        On Error Resume Next
        Version.cbSize = LenB(Version)
        If DllGetVersion(Version) = S_OK Then
            If Version.dwMajor = 6 And Version.dwMinor = 0 Then
                Value = 1
            ElseIf Version.dwMajor > 6 Or (Version.dwMajor = 6 And Version.dwMinor > 0) Then
                Value = 2
            End If
        End If
        Done = True
    End If
    ComCtlsSupportLevel = Value
End Function

Public Function ComCtlsW2KCompatibility() As Boolean
    Static Done As Boolean, Value As Boolean
    If Done = False Then
        Dim Version As OSVERSIONINFO
        On Error Resume Next
        Version.dwOSVersionInfoSize = LenB(Version)
        If GetVersionEx(Version) <> 0 Then
            With Version
                Const VER_PLATFORM_WIN32_NT As Long = 2
                If .dwPlatformID = VER_PLATFORM_WIN32_NT Then
                    If .dwMajorVersion = 5 And .dwMinorVersion = 0 Then Value = True
                End If
            End With
        End If
        Done = True
    End If
    ComCtlsW2KCompatibility = Value
End Function

Public Sub ComCtlsImlListImageIndex(ByVal Control As Object, ByVal ImageList As Variant, ByVal KeyOrIndex As Variant, ByRef ImageIndex As Long)
    Dim LngValue As Long
    Select Case VarType(KeyOrIndex)
        Case vbLong, vbInteger, vbByte
            LngValue = KeyOrIndex
        Case vbString
            Dim ImageListControl As Object
            If IsObject(ImageList) Then
                Set ImageListControl = ImageList
            ElseIf VarType(ImageList) = vbString Then
                If Not Control Is Nothing Then
                    Dim ControlEnum As Object, CompareName As String
                    For Each ControlEnum In Control.ControlsEnum
                        If TypeName(ControlEnum) = "ImageList" Then
                            CompareName = ProperControlName(ControlEnum)
                            If CompareName = ImageList And Not CompareName = vbNullString Then
                                Set ImageListControl = ControlEnum
                                Exit For
                            End If
                        End If
                    Next ControlEnum
                End If
            End If
            If Not ImageListControl Is Nothing Then
                On Error Resume Next
                LngValue = ImageListControl.ListImages(KeyOrIndex).Index
                On Error GoTo 0
            End If
            If LngValue = 0 Then Err.Raise Number:=35601, Description:="Element not found"
        Case vbDouble, vbSingle
            LngValue = CLng(KeyOrIndex)
        Case vbEmpty
        Case Else
            Err.Raise 13
    End Select
    If LngValue < 0 Then Err.Raise Number:=35600, Description:="Index out of bounds"
    ImageIndex = LngValue
End Sub

Public Function ComCtlsShowOpenFileDialog(ByVal hWndOwner As Long, ByVal Filter As String, ByVal DialogTitle As String, ByRef FileNameOut As String, Optional ByVal Flags As Long = 0) As Boolean
    Dim OFN As TOPENFILENAME
    Dim strBuffer As String
    Dim strFilter As String
    Dim lngNullPos As Long
    strBuffer = String$(32768, vbNullChar)
    If Len(FileNameOut) > 0 And Len(FileNameOut) < Len(strBuffer) Then
        Mid$(strBuffer, 1, Len(FileNameOut)) = FileNameOut
    End If
    strFilter = FormatOFNFilter(Filter)
    With OFN
        .lStructSize = LenB(OFN)
        .hWndOwner = hWndOwner
        .hInstance = App.hInstance
        If Len(strFilter) > 0 Then .lpstrFilter = StrPtr(strFilter)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(strBuffer)
        .nMaxFile = Len(strBuffer)
        If Len(DialogTitle) > 0 Then .lpstrTitle = StrPtr(DialogTitle)
        If Flags = 0 Then
            .Flags = OFN_EXPLORER Or OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOREADONLYRETURN
        Else
            .Flags = Flags
        End If
    End With
    If GetOpenFileNameW(OFN) <> 0 Then
        lngNullPos = InStr(strBuffer & vbNullChar, vbNullChar)
        If lngNullPos > 1 Then
            FileNameOut = Left$(strBuffer, lngNullPos - 1)
        Else
            FileNameOut = vbNullString
        End If
        ComCtlsShowOpenFileDialog = True
    End If
End Function

Public Function ComCtlsShowOpenFilesDialog(ByVal hWndOwner As Long, ByVal Filter As String, ByVal DialogTitle As String, ByRef FilePathsOut() As String, Optional ByVal Flags As Long = 0) As Boolean
    Dim OFN As TOPENFILENAME
    Dim strBuffer As String
    Dim strFilter As String
    Dim lngEnd As Long
    Dim strResult As String
    Dim arrTokens() As String
    Dim strDir As String
    Dim i As Long
    Erase FilePathsOut
    strBuffer = String$(65536, vbNullChar)
    strFilter = FormatOFNFilter(Filter)
    With OFN
        .lStructSize = LenB(OFN)
        .hWndOwner = hWndOwner
        .hInstance = App.hInstance
        If Len(strFilter) > 0 Then .lpstrFilter = StrPtr(strFilter)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(strBuffer)
        .nMaxFile = Len(strBuffer)
        If Len(DialogTitle) > 0 Then .lpstrTitle = StrPtr(DialogTitle)
        If Flags = 0 Then
            .Flags = OFN_EXPLORER Or OFN_ALLOWMULTISELECT Or OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST Or OFN_HIDEREADONLY
        Else
            .Flags = Flags Or OFN_EXPLORER Or OFN_ALLOWMULTISELECT
        End If
    End With
    If GetOpenFileNameW(OFN) <> 0 Then
        lngEnd = InStr(strBuffer & vbNullChar & vbNullChar, vbNullChar & vbNullChar)
        If lngEnd > 1 Then
            strResult = Left$(strBuffer, lngEnd - 1)
            If InStr(strResult, vbNullChar) <> 0 Then
                arrTokens = Split(strResult, vbNullChar)
                If UBound(arrTokens) >= 1 Then
                    strDir = arrTokens(0)
                    If Right$(strDir, 1) <> "\" Then strDir = strDir & "\"
                    ReDim FilePathsOut(0 To UBound(arrTokens) - 1) As String
                    For i = 1 To UBound(arrTokens)
                        FilePathsOut(i - 1) = strDir & arrTokens(i)
                    Next i
                    ComCtlsShowOpenFilesDialog = True
                End If
            Else
                ReDim FilePathsOut(0 To 0) As String
                FilePathsOut(0) = strResult
                ComCtlsShowOpenFilesDialog = True
            End If
        End If
    End If
End Function

Public Function ComCtlsShowSaveFileDialog(ByVal hWndOwner As Long, ByVal Filter As String, ByVal DialogTitle As String, ByRef FileNameOut As String, Optional ByVal Flags As Long = 0) As Boolean
    Dim OFN As TOPENFILENAME
    Dim strBuffer As String
    Dim strFilter As String
    Dim lngNullPos As Long
    strBuffer = String$(32768, vbNullChar)
    If Len(FileNameOut) > 0 And Len(FileNameOut) < Len(strBuffer) Then
        Mid$(strBuffer, 1, Len(FileNameOut)) = FileNameOut
    End If
    strFilter = FormatOFNFilter(Filter)
    With OFN
        .lStructSize = LenB(OFN)
        .hWndOwner = hWndOwner
        .hInstance = App.hInstance
        If Len(strFilter) > 0 Then .lpstrFilter = StrPtr(strFilter)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(strBuffer)
        .nMaxFile = Len(strBuffer)
        If Len(DialogTitle) > 0 Then .lpstrTitle = StrPtr(DialogTitle)
        If Flags = 0 Then
            .Flags = OFN_EXPLORER Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_OVERWRITEPROMPT
        Else
            .Flags = Flags
        End If
    End With
    If GetSaveFileNameW(OFN) <> 0 Then
        lngNullPos = InStr(strBuffer & vbNullChar, vbNullChar)
        If lngNullPos > 1 Then
            FileNameOut = Left$(strBuffer, lngNullPos - 1)
        Else
            FileNameOut = vbNullString
        End If
        ComCtlsShowSaveFileDialog = True
    End If
End Function

Private Function FormatOFNFilter(ByVal Filter As String) As String
    If Len(Filter) = 0 Then Exit Function
    FormatOFNFilter = Replace$(Filter, "|", vbNullChar)
    If Right$(FormatOFNFilter, 2) <> vbNullChar & vbNullChar Then
        If Right$(FormatOFNFilter, 1) = vbNullChar Then
            FormatOFNFilter = FormatOFNFilter & vbNullChar
        Else
            FormatOFNFilter = FormatOFNFilter & vbNullChar & vbNullChar
        End If
    End If
End Function

' --- Core Visual Styles Helpers ---

Public Function ActivateVisualStyles(ByVal hWnd As Long) As Long
    If hWnd = 0 Then Exit Function
    On Error Resume Next
    ActivateVisualStyles = SetWindowTheme(hWnd, 0&, 0&)
End Function

Public Function RemoveVisualStyles(ByVal hWnd As Long) As Long
    If hWnd = 0 Then Exit Function
    On Error Resume Next
    RemoveVisualStyles = SetWindowTheme(hWnd, StrPtr(" "), StrPtr(" "))
End Function

Public Function GetVisualStyles(ByVal hWnd As Long) As Long
    If hWnd = 0 Then Exit Function
    On Error Resume Next
    GetVisualStyles = GetWindowTheme(hWnd)
End Function

Public Function EnabledVisualStyles() As Boolean
    On Error Resume Next
    If GetComCtlVersion() >= 6 Then
        If IsThemeActive() <> 0 Then
            If IsAppThemed() <> 0 Then
                EnabledVisualStyles = True
            ElseIf (GetThemeAppProperties() And STAP_ALLOW_CONTROLS) <> 0 Then
                EnabledVisualStyles = True
            End If
        End If
    End If
End Function

Public Function GetComCtlVersion() As Long
    Static Done As Boolean, Value As Long
    If Done = False Then
        Dim Version As DLLVERSIONINFO
        On Error Resume Next
        Version.cbSize = LenB(Version)
        If DllGetVersion(Version) = S_OK Then Value = Version.dwMajor
        Done = True
    End If
    GetComCtlVersion = Value
End Function

' --- Core Shared Runtime Helpers ---

Public Function FileExists(ByVal PathName As String) As Boolean
    Const INVALID_FILE_ATTRIBUTES As Long = (-1)
    If Len(PathName) = 0 Then Exit Function
    Dim ExtendedPath As String
    If Left$(PathName, 4) = "\\?\" Then
        ExtendedPath = PathName
    ElseIf Left$(PathName, 2) = "\\" Then
        ExtendedPath = "\\?\UNC\" & Mid$(PathName, 3)
    ElseIf Mid$(PathName, 2, 1) = ":" Then
        ExtendedPath = "\\?\" & PathName
    Else
        ExtendedPath = PathName
    End If
    Dim dwAttributes As Long
    dwAttributes = GetFileAttributes(StrPtr(ExtendedPath))
    If dwAttributes <> INVALID_FILE_ATTRIBUTES Then
        If (dwAttributes And (vbDirectory Or vbVolume)) = 0 Then FileExists = True
    End If
End Function

Public Function GetClipboardText() As String
    Const CF_UNICODETEXT As Long = 13
    Dim lpText As Long, lpMem As Long, Length As Long
    If OpenClipboard(0) <> 0 Then
        If IsClipboardFormatAvailable(CF_UNICODETEXT) <> 0 Then
            lpText = GetClipboardData(CF_UNICODETEXT)
            If lpText <> 0 Then
                lpMem = GlobalLock(lpText)
                If lpMem <> 0 Then
                    Length = lStrLen(lpMem)
                    If Length > 0 Then
                        GetClipboardText = String(Length, vbNullChar)
                        lstrcpy StrPtr(GetClipboardText), lpMem
                    End If
                    GlobalUnlock lpText
                End If
            End If
        End If
        CloseClipboard
    End If
End Function

Public Function AccelCharCode(ByVal Caption As String) As Integer
    If Caption = vbNullString Then Exit Function
    Dim Pos As Long, Length As Long
    Length = Len(Caption)
    Pos = 1
    Do While Pos <= Length
        If Mid$(Caption, Pos, 1) = "&" Then
            If Pos < Length Then
                If Mid$(Caption, Pos + 1, 1) = "&" Then
                    Pos = Pos + 2
                Else
                    AccelCharCode = Asc(UCase$(Mid$(Caption, Pos + 1, 1)))
                    Pos = Pos + 2
                End If
            Else
                Pos = Pos + 1
            End If
        Else
            Pos = Pos + 1
        End If
    Loop
End Function

Public Function ProperControlName(ByVal Control As VB.Control) As String
    If Control Is Nothing Then Exit Function
    Dim Index As Long
    On Error Resume Next
    Index = Control.Index
    If Err.Number <> 0 Or Index < 0 Then ProperControlName = Control.Name Else ProperControlName = Control.Name & "(" & Index & ")"
    On Error GoTo 0
End Function

Public Function GetTopUserControl(ByVal UserControl As Object) As VB.UserControl
    If UserControl Is Nothing Then Exit Function
    Dim TopUserControl As VB.UserControl, TempUserControl As VB.UserControl
    CopyMemory TempUserControl, ObjPtr(UserControl), 4
    Set TopUserControl = TempUserControl
    CopyMemory TempUserControl, 0&, 4
    With TopUserControl
        If .ParentControls.Count > 0 Then
            Dim OldParentControlsType As VBRUN.ParentControlsType
            OldParentControlsType = .ParentControls.ParentControlsType
            .ParentControls.ParentControlsType = vbExtender
            If TypeOf .ParentControls(0) Is VB.VBControlExtender Then
                .ParentControls.ParentControlsType = vbNoExtender
                CopyMemory TempUserControl, ObjPtr(.ParentControls(0)), 4
                Set TopUserControl = TempUserControl
                CopyMemory TempUserControl, 0&, 4
                Dim TempParentControlsType As VBRUN.ParentControlsType
                Do
                    With TopUserControl
                        If .ParentControls.Count = 0 Then Exit Do
                        TempParentControlsType = .ParentControls.ParentControlsType
                        .ParentControls.ParentControlsType = vbExtender
                        If TypeOf .ParentControls(0) Is VB.VBControlExtender Then
                            .ParentControls.ParentControlsType = vbNoExtender
                            CopyMemory TempUserControl, ObjPtr(.ParentControls(0)), 4
                            Set TopUserControl = TempUserControl
                            CopyMemory TempUserControl, 0&, 4
                            .ParentControls.ParentControlsType = TempParentControlsType
                        Else
                            .ParentControls.ParentControlsType = TempParentControlsType
                            Exit Do
                        End If
                    End With
                Loop
            End If
            .ParentControls.ParentControlsType = OldParentControlsType
        End If
    End With
    Set GetTopUserControl = TopUserControl
End Function

Public Function MousePointerID(ByVal MousePointer As Integer) As Long
    Select Case MousePointer
        Case vbArrow
            Const IDC_ARROW As Long = 32512
            MousePointerID = IDC_ARROW
        Case vbCrosshair
            Const IDC_CROSS As Long = 32515
            MousePointerID = IDC_CROSS
        Case vbIbeam
            Const IDC_IBEAM As Long = 32513
            MousePointerID = IDC_IBEAM
        Case vbIconPointer    ' Obsolete, replaced Icon with Hand
            Const IDC_HAND As Long = 32649
            MousePointerID = IDC_HAND
        Case vbSizePointer, vbSizeAll
            Const IDC_SIZEALL As Long = 32646
            MousePointerID = IDC_SIZEALL
        Case vbSizeNESW
            Const IDC_SIZENESW As Long = 32643
            MousePointerID = IDC_SIZENESW
        Case vbSizeNS
            Const IDC_SIZENS As Long = 32645
            MousePointerID = IDC_SIZENS
        Case vbSizeNWSE
            Const IDC_SIZENWSE As Long = 32642
            MousePointerID = IDC_SIZENWSE
        Case vbSizeWE
            Const IDC_SIZEWE As Long = 32644
            MousePointerID = IDC_SIZEWE
        Case vbUpArrow
            Const IDC_UPARROW As Long = 32516
            MousePointerID = IDC_UPARROW
        Case vbHourglass
            Const IDC_WAIT As Long = 32514
            MousePointerID = IDC_WAIT
        Case vbNoDrop
            Const IDC_NO As Long = 32648
            MousePointerID = IDC_NO
        Case vbArrowHourglass
            Const IDC_APPSTARTING As Long = 32650
            MousePointerID = IDC_APPSTARTING
        Case vbArrowQuestion
            Const IDC_HELP As Long = 32651
            MousePointerID = IDC_HELP
        Case 16
            Const IDC_WAITCD As Long = 32663    ' Undocumented
            MousePointerID = IDC_WAITCD
    End Select
End Function

Public Function OLEFontIsEqual(ByVal Font As StdFont, ByVal FontOther As StdFont) As Boolean
    If Font Is Nothing Then
        If FontOther Is Nothing Then OLEFontIsEqual = True
    ElseIf FontOther Is Nothing Then
        OLEFontIsEqual = False
    Else
        If Font.Name = FontOther.Name And Font.Size = FontOther.Size And Font.Charset = FontOther.Charset And Font.Weight = FontOther.Weight And _
            Font.Underline = FontOther.Underline And Font.Italic = FontOther.Italic And Font.Strikethrough = FontOther.Strikethrough Then
            OLEFontIsEqual = True
        End If
    End If
End Function

Public Function CreateGDIFontFromOLEFont(ByVal Font As StdFont) As Long
    If Font Is Nothing Then Exit Function
    Dim LF As LOGFONT, FontName As String
    With LF
        FontName = Left$(Font.Name, LF_FACESIZE - 1)
        If LenB(FontName) > 0 Then CopyMemory .lfFaceName(0), ByVal StrPtr(FontName), LenB(FontName)
        .lfHeight = -MulDiv(CLng(Font.Size * 100), DPI_Y(), 7200)
        .lfWeight = Font.Weight
        If Font.Italic = True Then .lfItalic = 1 Else .lfItalic = 0
        If Font.Strikethrough = True Then .lfStrikeOut = 1 Else .lfStrikeOut = 0
        If Font.Underline = True Then .lfUnderline = 1 Else .lfUnderline = 0
        .lfQuality = DEFAULT_QUALITY
        .lfCharSet = CByte(Font.Charset And &HFF)
    End With
    CreateGDIFontFromOLEFont = CreateFontIndirect(LF)
End Function

Public Function CloneOLEFont(ByVal Font As IFont) As StdFont
    If Font Is Nothing Then Exit Function
    Font.Clone CloneOLEFont
End Function

Public Function GDIFontFromOLEFont(ByVal Font As IFont) As Long
    If Font Is Nothing Then Exit Function
    GDIFontFromOLEFont = Font.hFont
End Function

Public Function GetShiftStateFromParam(ByVal wParam As Long) As ShiftConstants
    Const MK_SHIFT As Long = &H4, MK_CONTROL As Long = &H8
    If (wParam And MK_SHIFT) = MK_SHIFT Then GetShiftStateFromParam = vbShiftMask
    If (wParam And MK_CONTROL) = MK_CONTROL Then GetShiftStateFromParam = GetShiftStateFromParam Or vbCtrlMask
    If GetKeyState(vbKeyMenu) < 0 Then GetShiftStateFromParam = GetShiftStateFromParam Or vbAltMask
End Function

Public Function GetMouseStateFromParam(ByVal wParam As Long) As MouseButtonConstants
    Const MK_LBUTTON As Long = &H1, MK_RBUTTON As Long = &H2, MK_MBUTTON As Long = &H10
    If (wParam And MK_LBUTTON) = MK_LBUTTON Then GetMouseStateFromParam = vbLeftButton
    If (wParam And MK_RBUTTON) = MK_RBUTTON Then GetMouseStateFromParam = GetMouseStateFromParam Or vbRightButton
    If (wParam And MK_MBUTTON) = MK_MBUTTON Then GetMouseStateFromParam = GetMouseStateFromParam Or vbMiddleButton
End Function

Public Function GetShiftStateFromMsg() As ShiftConstants
    If GetKeyState(vbKeyShift) < 0 Then GetShiftStateFromMsg = vbShiftMask
    If GetKeyState(vbKeyControl) < 0 Then GetShiftStateFromMsg = GetShiftStateFromMsg Or vbCtrlMask
    If GetKeyState(vbKeyMenu) < 0 Then GetShiftStateFromMsg = GetShiftStateFromMsg Or vbAltMask
End Function

Public Function GetMouseStateFromMsg() As MouseButtonConstants
    If GetKeyState(vbLeftButton) < 0 Then GetMouseStateFromMsg = vbLeftButton
    If GetKeyState(vbRightButton) < 0 Then GetMouseStateFromMsg = GetMouseStateFromMsg Or vbRightButton
    If GetKeyState(vbMiddleButton) < 0 Then GetMouseStateFromMsg = GetMouseStateFromMsg Or vbMiddleButton
End Function

Public Function InIDE(Optional ByRef b As Boolean = True) As Boolean
    If b = True Then Debug.Assert Not InIDE(InIDE) Else b = True
End Function

Public Function PtrToObj(ByVal ObjectPointer As Long) As Object
    If ObjectPointer = 0 Then Exit Function
    Dim TempObj As Object
    CopyMemory TempObj, ObjectPointer, 4
    Set PtrToObj = TempObj
    CopyMemory TempObj, 0&, 4
End Function

Public Function ProcPtr(ByVal Address As Long) As Long
    ProcPtr = Address
End Function

Public Function LoByte(ByVal Word As Integer) As Byte
    LoByte = Word And &HFF
End Function

Public Function HiByte(ByVal Word As Integer) As Byte
    HiByte = (Word And &HFF00&) \ &H100
End Function

Public Function MakeWord(ByVal LoByte As Byte, ByVal HiByte As Byte) As Integer
    If (HiByte And &H80) <> 0 Then
        MakeWord = ((HiByte * &H100&) Or LoByte) Or &HFFFF0000
    Else
        MakeWord = (HiByte * &H100) Or LoByte
    End If
End Function

Public Function LoWord(ByVal DWord As Long) As Integer
    If DWord And &H8000& Then
        LoWord = DWord Or &HFFFF0000
    Else
        LoWord = DWord And &HFFFF&
    End If
End Function

Public Function HiWord(ByVal DWord As Long) As Integer
    HiWord = (DWord And &HFFFF0000) \ &H10000
End Function

Public Function MakeDWord(ByVal LoWord As Integer, ByVal HiWord As Integer) As Long
    MakeDWord = (CLng(HiWord) * &H10000) Or (LoWord And &HFFFF&)
End Function

Public Function Get_X_lParam(ByVal lParam As Long) As Long
    Get_X_lParam = lParam And &H7FFF&
    If lParam And &H8000& Then Get_X_lParam = Get_X_lParam Or &HFFFF8000
End Function

Public Function Get_Y_lParam(ByVal lParam As Long) As Long
    Get_Y_lParam = (lParam And &H7FFF0000) \ &H10000
    If lParam And &H80000000 Then Get_Y_lParam = Get_Y_lParam Or &HFFFF8000
End Function

Public Function UTF32CodePoint_To_UTF16(ByVal CodePoint As Long) As String
    If CodePoint >= &HFFFF8000 And CodePoint <= &H10FFFF Then
        Dim HW As Integer, LW As Integer
        If CodePoint < &H10000 Then
            HW = 0
            LW = CUIntToInt(CodePoint And &HFFFF&)
        Else
            CodePoint = CodePoint - &H10000
            HW = (CodePoint \ &H400) + &HD800
            LW = (CodePoint Mod &H400) + &HDC00
        End If
        If HW = 0 Then UTF32CodePoint_To_UTF16 = ChrW(LW) Else UTF32CodePoint_To_UTF16 = ChrW(HW) & ChrW(LW)
    End If
End Function

Public Function StrToVar(ByVal Text As String) As Variant
    If Text = vbNullString Then
        StrToVar = Empty
    Else
        Dim b() As Byte
        b() = Text
        StrToVar = b()
    End If
End Function

Public Function VarToStr(ByVal Bytes As Variant) As String
    If IsEmpty(Bytes) Then
        VarToStr = vbNullString
    Else
        Dim b() As Byte
        b() = Bytes
        VarToStr = b()
    End If
End Function

Public Function UnsignedAdd(ByVal Start As Long, ByVal Incr As Long) As Long
    UnsignedAdd = ((Start Xor &H80000000) + Incr) Xor &H80000000
End Function

Public Function CUIntToInt(ByVal Value As Long) As Integer
    Const OFFSET_2 As Long = 65536
    Const MAXINT_2 As Integer = 32767
    If Value < 0 Or Value >= OFFSET_2 Then Err.Raise 6
    If Value <= MAXINT_2 Then
        CUIntToInt = Value
    Else
        CUIntToInt = Value - OFFSET_2
    End If
End Function

Public Function CIntToUInt(ByVal Value As Integer) As Long
    Const OFFSET_2 As Long = 65536
    If Value < 0 Then
        CIntToUInt = Value + OFFSET_2
    Else
        CIntToUInt = Value
    End If
End Function

Public Function CLngToULng(ByVal Value As Long) As Double
    Const OFFSET_4 As Double = 4294967296#
    If Value < 0 Then
        CLngToULng = Value + OFFSET_4
    Else
        CLngToULng = Value
    End If
End Function

Public Function DPI_X() As Long
    Const LOGPIXELSX As Long = 88
    Dim hDCScreen As Long
    hDCScreen = GetDC(0)
    If hDCScreen <> 0 Then
        DPI_X = GetDeviceCaps(hDCScreen, LOGPIXELSX)
        ReleaseDC 0, hDCScreen
    End If
End Function

Public Function DPI_Y() As Long
    Const LOGPIXELSY As Long = 90
    Dim hDCScreen As Long
    hDCScreen = GetDC(0)
    If hDCScreen <> 0 Then
        DPI_Y = GetDeviceCaps(hDCScreen, LOGPIXELSY)
        ReleaseDC 0, hDCScreen
    End If
End Function

Public Function DPICorrectionFactor() As Single
    Static Done As Boolean, Value As Single
    If Done = False Then
        Dim lDpiX As Long
        lDpiX = DPI_X()
        If lDpiX > 0 And Screen.TwipsPerPixelX > 0 Then
            Value = ((96 / lDpiX) * 15) / Screen.TwipsPerPixelX
        Else
            Value = 1!
        End If
        Done = True
    End If
    ' Returns exactly 1 when no corrections are required.
    DPICorrectionFactor = Value
End Function

Public Function CHimetricToPixel_X(ByVal Width As Long) As Long
    Const HIMETRIC_PER_INCH As Long = 2540
    CHimetricToPixel_X = (Width * DPI_X()) / HIMETRIC_PER_INCH
End Function

Public Function CHimetricToPixel_Y(ByVal Height As Long) As Long
    Const HIMETRIC_PER_INCH As Long = 2540
    CHimetricToPixel_Y = (Height * DPI_Y()) / HIMETRIC_PER_INCH
End Function

Public Function PixelsPerDIP_X() As Single
    Static Done As Boolean, Value As Single
    If Done = False Then
        Value = (DPI_X() / 96)
        Done = True
    End If
    PixelsPerDIP_X = Value
End Function

Public Function PixelsPerDIP_Y() As Single
    Static Done As Boolean, Value As Single
    If Done = False Then
        Value = (DPI_Y() / 96)
        Done = True
    End If
    PixelsPerDIP_Y = Value
End Function

Public Function WinColor(ByVal Color As Long, Optional ByVal hPal As Long) As Long
    If OleTranslateColor(Color, hPal, WinColor) <> 0 Then WinColor = -1
End Function

Public Function PictureFromPath(ByVal PathName As String) As IPictureDisp
    If Len(PathName) = 0 Then Exit Function
    Dim IID As CLSID, NewPicture As IPicture
    With IID
        .Data1 = &H7BF80980
        .Data2 = &HBF32
        .Data3 = &H101A
        .Data4(0) = &H8B
        .Data4(1) = &HBB
        .Data4(3) = &HAA
        .Data4(5) = &H30
        .Data4(6) = &HC
        .Data4(7) = &HAB
    End With
    If OleLoadPicturePath(StrPtr(PathName), 0, 0, 0, IID, NewPicture) = 0 Then Set PictureFromPath = NewPicture
End Function

Public Function PictureFromHandle(ByVal Handle As Long, ByVal PicType As VBRUN.PictureTypeConstants) As IPictureDisp
    If Handle = 0 Then Exit Function
    Dim PICD As PICTDESC, IID As CLSID, NewPicture As IPicture
    With PICD
        .cbSizeOfStruct = LenB(PICD)
        .PicType = PicType
        .hImage = Handle
    End With
    With IID
        .Data1 = &H7BF80980
        .Data2 = &HBF32
        .Data3 = &H101A
        .Data4(0) = &H8B
        .Data4(1) = &HBB
        .Data4(3) = &HAA
        .Data4(5) = &H30
        .Data4(6) = &HC
        .Data4(7) = &HAB
    End With
    If OleCreatePictureIndirect(PICD, IID, 1, NewPicture) = 0 Then Set PictureFromHandle = NewPicture
End Function

Public Function BitmapHandleFromPicture(ByVal Picture As IPictureDisp, Optional ByVal BackColor As OLE_COLOR) As Long
    If Picture Is Nothing Then Exit Function
    With Picture
        If .Handle <> 0 Then
            Dim hDCScreen As Long, hDC As Long, hBmp As Long, hBmpOld As Long
            Dim CX As Long, CY As Long, Brush As Long
            CX = CHimetricToPixel_X(.Width)
            CY = CHimetricToPixel_Y(.Height)
            If CX <= 0 Or CY <= 0 Then Exit Function
            Brush = CreateSolidBrush(WinColor(BackColor))
            hDCScreen = GetDC(0)
            If hDCScreen <> 0 Then
                hDC = CreateCompatibleDC(hDCScreen)
                If hDC <> 0 Then
                    hBmp = CreateCompatibleBitmap(hDCScreen, CX, CY)
                    If hBmp <> 0 Then
                        hBmpOld = SelectObject(hDC, hBmp)
                        If .Type = vbPicTypeIcon Then
                            Const DI_NORMAL As Long = &H3
                            DrawIconEx hDC, 0, 0, .Handle, CX, CY, 0, Brush, DI_NORMAL
                        Else
                            Dim RC As RECT
                            RC.Right = CX
                            RC.Bottom = CY
                            FillRect hDC, RC, Brush
                            .Render hDC Or 0&, 0&, 0&, CX Or 0&, CY Or 0&, 0&, .Height, .Width, -.Height, ByVal 0&
                        End If
                        SelectObject hDC, hBmpOld
                        BitmapHandleFromPicture = hBmp
                    End If
                    DeleteDC hDC
                End If
                ReleaseDC 0, hDCScreen
            End If
            DeleteObject Brush
        End If
    End With
End Function

Public Sub RenderPicture(ByVal Picture As IPicture, ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, Optional ByVal CX As Long, Optional ByVal CY As Long, Optional ByRef RenderFlag As Integer)
    ' RenderFlag is passed as an optional parameter ByRef.
    ' It is ignored for icons and metafiles.
    ' 0 = render method unknown, determine it and update parameter
    ' 1 = StdPicture.Render
    ' 2 = GdiAlphaBlend
    If Picture Is Nothing Or hDC = 0 Then Exit Sub
    With Picture
        If .Handle <> 0 Then
            If CX = 0 Then CX = CHimetricToPixel_X(.Width)
            If CY = 0 Then CY = CHimetricToPixel_Y(.Height)
            If CX <= 0 Or CY <= 0 Then Exit Sub
            If .Type = vbPicTypeIcon Then
                Const DI_NORMAL As Long = &H3
                DrawIconEx hDC, X, Y, .Handle, CX, CY, 0, 0, DI_NORMAL
            Else
                Dim HasAlpha As Boolean
                If .Type = vbPicTypeBitmap Then
                    If RenderFlag = 0 Then
                        Const PICTURE_TRANSPARENT As Long = &H2
                        If (.Attributes And PICTURE_TRANSPARENT) = 0 Then    ' Exclude GIF
                            Dim Bmp As BITMAP
                            GetObjectAPI .Handle, LenB(Bmp), Bmp
                            If Bmp.BMBitsPixel = 32 And Bmp.BMBits <> 0 And Bmp.BMHeight <> 0 And Bmp.BMWidthBytes > 0 Then
                                Dim SA1D As SAFEARRAY1D, b() As Byte
                                With SA1D
                                    .cDims = 1
                                    .fFeatures = 0
                                    .cbElements = 1
                                    .cLocks = 0
                                    .pvData = Bmp.BMBits
                                    .Bounds.lLbound = 0
                                    .Bounds.cElements = Bmp.BMWidthBytes * Abs(Bmp.BMHeight)
                                End With
                                CopyMemory ByVal ArrPtr(b()), VarPtr(SA1D), 4
                                Dim i As Long, j As Long, Pos As Long
                                For i = 0 To (Abs(Bmp.BMHeight) - 1)
                                    Pos = i * Bmp.BMWidthBytes
                                    For j = (Pos + 3) To (Pos + Bmp.BMWidthBytes - 1) Step 4
                                        If HasAlpha = False Then HasAlpha = (b(j) > 0)
                                        If HasAlpha = True Then
                                            If b(j - 1) > b(j) Then
                                                HasAlpha = False
                                                i = Abs(Bmp.BMHeight) - 1
                                                Exit For
                                            ElseIf b(j - 2) > b(j) Then
                                                HasAlpha = False
                                                i = Abs(Bmp.BMHeight) - 1
                                                Exit For
                                            ElseIf b(j - 3) > b(j) Then
                                                HasAlpha = False
                                                i = Abs(Bmp.BMHeight) - 1
                                                Exit For
                                            End If
                                        End If
                                    Next j
                                Next i
                                CopyMemory ByVal ArrPtr(b()), 0&, 4
                            End If
                        End If
                        If HasAlpha = False Then RenderFlag = 1 Else RenderFlag = 2
                    ElseIf RenderFlag = 2 Then
                        HasAlpha = True
                    End If
                End If
                If HasAlpha = False Then
                    .Render hDC Or 0&, X Or 0&, Y Or 0&, CX Or 0&, CY Or 0&, 0&, .Height, .Width, -.Height, ByVal 0&
                Else
                    Dim hDCBmp As Long, hBmpOld As Long
                    hDCBmp = CreateCompatibleDC(0)
                    If hDCBmp <> 0 Then
                        hBmpOld = SelectObject(hDCBmp, .Handle)
                        GdiAlphaBlend hDC, X, Y, CX, CY, hDCBmp, 0, 0, CHimetricToPixel_X(.Width), CHimetricToPixel_Y(.Height), &H1FF0000
                        SelectObject hDCBmp, hBmpOld
                        DeleteDC hDCBmp
                    End If
                End If
            End If
        End If
    End With
End Sub

Public Function ComCtlsDesignContainerBackColor(ByVal ExtenderObj As Object, ByVal FallbackColor As OLE_COLOR) As OLE_COLOR
    ComCtlsDesignContainerBackColor = FallbackColor
    On Error Resume Next
    Dim Cont As Object
    If Not ExtenderObj Is Nothing Then Set Cont = ExtenderObj.Container
    Dim Depth As Long
    Do While Not Cont Is Nothing And Depth < 16
        Depth = Depth + 1
        Dim IsTrans As Boolean
        IsTrans = False
        Err.Clear
        IsTrans = CBool(Cont.Transparent)
        If Err.Number = 0 And IsTrans = True Then
            Dim NextCont As Object
            Set NextCont = Nothing
            Err.Clear
            Set NextCont = Cont.Container
            If Err.Number = 0 And Not NextCont Is Nothing Then
                Set Cont = NextCont
            Else
                Exit Do
            End If
        Else
            Err.Clear
            Dim Clr As OLE_COLOR
            Clr = Cont.BackColor
            If Err.Number = 0 Then ComCtlsDesignContainerBackColor = Clr
            Exit Do
        End If
    Loop
    On Error GoTo 0
End Function
