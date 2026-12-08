Attribute VB_Name = "Common"
Option Explicit

Private Type MSGBOXPARAMS
    cbSize As Long
    hwndOwner As Long
    hInstance As Long
    lpszText As Long
    lpszCaption As Long
    dwStyle As Long
    lpszIcon As Long
    dwContextHelpID As Long
    lpfnMsgBoxCallback As Long
    dwLanguageId As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type CLSID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Private Const MAX_PATH As Long = 260
Private Type WIN32_FIND_DATA
    dwFileAttributes As Long
    ftCreationTime As FILETIME
    ftLastAccessTime As FILETIME
    ftLastWriteTime As FILETIME
    nFileSizeHigh As Long
    nFileSizeLow As Long
    dwReserved0 As Long
    dwReserved1 As Long
    lpszFileName(0 To ((MAX_PATH * 2) - 1)) As Byte
    lpszAlternateFileName(0 To ((14 * 2) - 1)) As Byte
End Type

Private Type VS_FIXEDFILEINFO
    dwSignature As Long
    dwStrucVersionLo As Integer
    dwStrucVersionHi As Integer
    dwFileVersionMSLo As Integer
    dwFileVersionMSHi As Integer
    dwFileVersionLSLo As Integer
    dwFileVersionLSHi As Integer
    dwProductVersionMSLo As Integer
    dwProductVersionMSHi As Integer
    dwProductVersionLSLo As Integer
    dwProductVersionLSHi As Integer
    dwFileFlagsMask As Long
    dwFileFlags As Long
    dwFileOS As Long
    dwFileType As Long
    dwFileSubtype As Long
    dwFileDateMS As Long
    dwFileDateLS As Long
End Type

Private Type MONITORINFO
    cbSize As Long
    RCMonitor As RECT
    RCWork As RECT
    dwFlags As Long
End Type

Private Type FLASHWINFO
    cbSize As Long
    hWnd As Long
    dwFlags As Long
    uCount As Long
    dwTimeout As Long
End Type

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function MessageBoxIndirect Lib "user32" Alias "MessageBoxIndirectW" (ByRef lpMsgBoxParams As MSGBOXPARAMS) As Long
Private Declare Function GetActiveWindow Lib "user32" () As Long
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As Long) As Long
Private Declare Function SetFileAttributes Lib "kernel32" Alias "SetFileAttributesW" (ByVal lpFileName As Long, ByVal dwFileAttributes As Long) As Long
Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function GetFileSize Lib "kernel32" (ByVal hFile As Long, ByRef lpFileSizeHigh As Long) As Long
Private Declare Function GetFileTime Lib "kernel32" (ByVal hFile As Long, ByVal lpCreationTime As Long, ByVal lpLastAccessTime As Long, ByVal lpLastWriteTime As Long) As Long
Private Declare Function FileTimeToLocalFileTime Lib "kernel32" (ByVal lpFileTime As Long, ByVal lpLocalFileTime As Long) As Long
Private Declare Function FileTimeToSystemTime Lib "kernel32" (ByVal lpFileTime As Long, ByVal lpSystemTime As Long) As Long
Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileW" (ByVal lpFileName As Long, ByRef lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileW" (ByVal hFindFile As Long, ByRef lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function MonitorFromWindow Lib "user32" (ByVal hWnd As Long, ByVal dwFlags As Long) As Long
Private Declare Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoW" (ByVal hMonitor As Long, ByRef lpMI As MONITORINFO) As Long
Private Declare Function GetVolumePathName Lib "kernel32" Alias "GetVolumePathNameW" (ByVal lpFileName As Long, ByVal lpVolumePathName As Long, ByVal cch As Long) As Long
Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationW" (ByVal lpRootPathName As Long, ByVal lpVolumeNameBuffer As Long, ByVal nVolumeNameSize As Long, ByRef lpVolumeSerialNumber As Long, ByRef lpMaximumComponentLength As Long, ByRef lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As Long, ByVal nFileSystemNameSize As Long) As Long
Private Declare Function CreateDirectory Lib "kernel32" Alias "CreateDirectoryW" (ByVal lpPathName As Long, ByVal lpSecurityAttributes As Long) As Long
Private Declare Function RemoveDirectory Lib "kernel32" Alias "RemoveDirectoryW" (ByVal lpPathName As Long) As Long
Private Declare Function GetFileVersionInfo Lib "Version" Alias "GetFileVersionInfoW" (ByVal lpFileName As Long, ByVal dwHandle As Long, ByVal dwLen As Long, ByVal lpData As Long) As Long
Private Declare Function GetFileVersionInfoSize Lib "Version" Alias "GetFileVersionInfoSizeW" (ByVal lpFileName As Long, ByVal lpdwHandle As Long) As Long
Private Declare Function VerQueryValue Lib "Version" Alias "VerQueryValueW" (ByVal lpBlock As Long, ByVal lpSubBlock As Long, ByRef lplpBuffer As Long, ByRef puLen As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function GetCommandLine Lib "kernel32" Alias "GetCommandLineW" () As Long
Private Declare Function PathGetArgs Lib "shlwapi" Alias "PathGetArgsW" (ByVal lpszPath As Long) As Long
Private Declare Function SysReAllocString Lib "oleaut32" (ByVal pbString As Long, ByVal pszStrPtr As Long) As Long
Private Declare Function VarDecFromI8 Lib "oleaut32" (ByVal LoDWord As Long, ByVal HiDWord As Long, ByRef pDecOut As Variant) As Long
Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As Long, ByVal lpFileName As Long, ByVal nSize As Long) As Long
Private Declare Function OpenClipboard Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function EmptyClipboard Lib "user32" () As Long
Private Declare Function CloseClipboard Lib "user32" () As Long
Private Declare Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextW" (ByVal hWnd As Long, ByVal lpString As Long, ByVal cch As Long) As Long
Private Declare Function GetWindowTextLength Lib "user32" Alias "GetWindowTextLengthW" (ByVal hWnd As Long) As Long
Private Declare Function GetClassName Lib "user32" Alias "GetClassNameW" (ByVal hWnd As Long, ByVal lpClassName As Long, ByVal nMaxCount As Long) As Long
Private Declare Function GetSystemWindowsDirectory Lib "kernel32" Alias "GetSystemWindowsDirectoryW" (ByVal lpBuffer As Long, ByVal nSize As Long) As Long
Private Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryW" (ByVal lpBuffer As Long, ByVal nSize As Long) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Function GetMenu Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function FlashWindowEx Lib "user32" (ByRef pFWI As FLASHWINFO) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function RedrawWindow Lib "user32" (ByVal hWnd As Long, ByVal lprcUpdate As Long, ByVal hrgnUpdate As Long, ByVal fuRedraw As Long) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As Long) As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function OleLoadPicture Lib "oleaut32" (ByVal pStream As IUnknown, ByVal lSize As Long, ByVal fRunmode As Long, ByRef riid As Any, ByRef pIPicture As IPicture) As Long
Private Declare Function CreateStreamOnHGlobal Lib "ole32" (ByVal hGlobal As Long, ByVal fDeleteOnRelease As Long, ByRef pStream As IUnknown) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long

' (VB-Overwrite)
Public Function MsgBox(ByVal Prompt As String, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, Optional ByVal Title As String) As VbMsgBoxResult
    Dim MSGBOXP As MSGBOXPARAMS
    With MSGBOXP
        .cbSize = LenB(MSGBOXP)
        If (Buttons And vbSystemModal) = 0 Then
            If Not Screen.ActiveForm Is Nothing Then
                .hwndOwner = Screen.ActiveForm.hWnd
            Else
                .hwndOwner = GetActiveWindow()
            End If
        Else
            .hwndOwner = GetForegroundWindow()
        End If
        .hInstance = App.hInstance
        .lpszText = StrPtr(Prompt)
        If Title = vbNullString Then Title = App.Title
        .lpszCaption = StrPtr(Title)
        .dwStyle = Buttons
    End With
    MsgBox = MessageBoxIndirect(MSGBOXP)
End Function

' (VB-Overwrite)
Public Sub SendKeys(ByRef Text As String, Optional ByRef Wait As Boolean)
    CreateObject("WScript.Shell").SendKeys Text, Wait
End Sub

' (VB-Overwrite)
Public Function GetAttr(ByVal PathName As String) As VbFileAttribute
    Const INVALID_FILE_ATTRIBUTES As Long = (-1)
    Const FILE_ATTRIBUTE_NORMAL As Long = &H80
    If Left$(PathName, 2) = "\\" Then PathName = "UNC\" & Mid$(PathName, 3)
    Dim dwAttributes As Long
    dwAttributes = GetFileAttributes(StrPtr("\\?\" & PathName))
    If dwAttributes = INVALID_FILE_ATTRIBUTES Then
        Err.Raise 53
    ElseIf dwAttributes = FILE_ATTRIBUTE_NORMAL Then
        GetAttr = vbNormal
    Else
        GetAttr = dwAttributes
    End If
End Function

' (VB-Overwrite)
Public Sub SetAttr(ByVal PathName As String, ByVal Attributes As VbFileAttribute)
    Const FILE_ATTRIBUTE_NORMAL As Long = &H80
    Dim dwAttributes As Long
    If Attributes = vbNormal Then
        dwAttributes = FILE_ATTRIBUTE_NORMAL
    Else
        If (Attributes And (vbVolume Or vbDirectory Or vbAlias)) <> 0 Then Err.Raise 5
        dwAttributes = Attributes
    End If
    If Left$(PathName, 2) = "\\" Then PathName = "UNC\" & Mid$(PathName, 3)
    If SetFileAttributes(StrPtr("\\?\" & PathName), dwAttributes) = 0 Then Err.Raise 53
End Sub

' (VB-Overwrite)
Public Function Dir(Optional ByVal PathMask As String, Optional ByVal Attributes As VbFileAttribute = vbNormal) As String
    Const INVALID_HANDLE_VALUE As Long = (-1)
    Const FILE_ATTRIBUTE_NORMAL As Long = &H80
    Static hFindFile As Long, AttributesCache As VbFileAttribute
    If Attributes = vbVolume Then    ' Exact match
        ' If any other attribute is specified, vbVolume is ignored.
        If hFindFile <> 0 Then
            FindClose hFindFile
            hFindFile = 0
        End If
        Dim VolumePathBuffer As String, VolumeNameBuffer As String
        If Len(PathMask) = 0 Then
            VolumeNameBuffer = String$(MAX_PATH, vbNullChar)
            If GetVolumeInformation(0, StrPtr(VolumeNameBuffer), Len(VolumeNameBuffer), ByVal 0, ByVal 0, ByVal 0, 0, 0) <> 0 Then Dir = Left$(VolumeNameBuffer, InStr(VolumeNameBuffer, vbNullChar) - 1)
        Else
            VolumePathBuffer = String$(MAX_PATH, vbNullChar)
            If Left$(PathMask, 2) = "\\" Then PathMask = "UNC\" & Mid$(PathMask, 3)
            If GetVolumePathName(StrPtr("\\?\" & PathMask), StrPtr(VolumePathBuffer), Len(VolumePathBuffer)) <> 0 Then
                VolumePathBuffer = Left$(VolumePathBuffer, InStr(VolumePathBuffer, vbNullChar) - 1)
                VolumeNameBuffer = String$(MAX_PATH, vbNullChar)
                If GetVolumeInformation(StrPtr(VolumePathBuffer), StrPtr(VolumeNameBuffer), Len(VolumeNameBuffer), ByVal 0, ByVal 0, ByVal 0, 0, 0) <> 0 Then Dir = Left$(VolumeNameBuffer, InStr(VolumeNameBuffer, vbNullChar) - 1)
            End If
        End If
    Else
        Dim FD As WIN32_FIND_DATA, dwMask As Long
        If Len(PathMask) = 0 Then
            If hFindFile <> 0 Then
                If FindNextFile(hFindFile, FD) = 0 Then
                    FindClose hFindFile
                    hFindFile = 0
                    Exit Function
                End If
            Else
                Err.Raise 5
                Exit Function
            End If
        Else
            If hFindFile <> 0 Then
                FindClose hFindFile
                hFindFile = 0
            End If
            Select Case Right$(PathMask, 1)
                Case "\", ":", "/"
                    PathMask = PathMask & "*.*"
            End Select
            AttributesCache = Attributes
            If Left$(PathMask, 2) = "\\" Then PathMask = "UNC\" & Mid$(PathMask, 3)
            hFindFile = FindFirstFile(StrPtr("\\?\" & PathMask), FD)
            If hFindFile = INVALID_HANDLE_VALUE Then
                hFindFile = 0
                If Err.LastDllError > 12 Then Err.Raise 52
                Exit Function
            End If
        End If
        Do
            If FD.dwFileAttributes = FILE_ATTRIBUTE_NORMAL Then
                dwMask = 0    ' Found
            Else
                dwMask = FD.dwFileAttributes And (Not AttributesCache) And &H16
            End If
            If dwMask = 0 Then
                Dir = Left$(FD.lpszFileName(), InStr(FD.lpszFileName(), vbNullChar) - 1)
                If FD.dwFileAttributes And vbDirectory Then
                    If Dir <> "." And Dir <> ".." Then Exit Do    ' Exclude self and relative path aliases
                Else
                    Exit Do
                End If
            End If
            If FindNextFile(hFindFile, FD) = 0 Then
                FindClose hFindFile
                hFindFile = 0
                Exit Do
            End If
        Loop
    End If
End Function

' (VB-Overwrite)
Public Sub MkDir(ByVal PathName As String)
    If Left$(PathName, 2) = "\\" Then PathName = "UNC\" & Mid$(PathName, 3)
    If CreateDirectory(StrPtr("\\?\" & PathName), 0) = 0 Then
        Const ERROR_PATH_NOT_FOUND As Long = 3
        If Err.LastDllError = ERROR_PATH_NOT_FOUND Then
            Err.Raise 76
        Else
            Err.Raise 75
        End If
    End If
End Sub

' (VB-Overwrite)
Public Sub RmDir(ByVal PathName As String)
    If Left$(PathName, 2) = "\\" Then PathName = "UNC\" & Mid$(PathName, 3)
    If RemoveDirectory(StrPtr("\\?\" & PathName)) = 0 Then
        Const ERROR_FILE_NOT_FOUND As Long = 2
        If Err.LastDllError = ERROR_FILE_NOT_FOUND Then
            Err.Raise 76
        Else
            Err.Raise 75
        End If
    End If
End Sub

' (VB-Overwrite)
Public Function FileLen(ByVal PathName As String) As Variant
    Const INVALID_HANDLE_VALUE As Long = (-1), INVALID_FILE_SIZE As Long = (-1)
    Const GENERIC_READ As Long = &H80000000, FILE_SHARE_READ As Long = &H1, OPEN_EXISTING As Long = 3, FILE_FLAG_SEQUENTIAL_SCAN As Long = &H8000000
    Dim hFile As Long
    If Left$(PathName, 2) = "\\" Then PathName = "UNC\" & Mid$(PathName, 3)
    hFile = CreateFile(StrPtr("\\?\" & PathName), GENERIC_READ, FILE_SHARE_READ, 0, OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN, 0)
    If hFile <> INVALID_HANDLE_VALUE Then
        Dim LoDWord As Long, HiDWord As Long
        LoDWord = GetFileSize(hFile, HiDWord)
        CloseHandle hFile
        If LoDWord <> INVALID_FILE_SIZE Then
            FileLen = CDec(0)
            VarDecFromI8 LoDWord, HiDWord, FileLen
        Else
            FileLen = Null
        End If
    Else
        Err.Raise Number:=53, Description:="File not found: '" & PathName & "'"
    End If
End Function

' (VB-Overwrite)
Public Function FileDateTime(ByVal PathName As String) As Date
    Const INVALID_HANDLE_VALUE As Long = (-1)
    Const GENERIC_READ As Long = &H80000000, FILE_SHARE_READ As Long = &H1, OPEN_EXISTING As Long = 3, FILE_FLAG_SEQUENTIAL_SCAN As Long = &H8000000
    Dim hFile As Long
    If Left$(PathName, 2) = "\\" Then PathName = "UNC\" & Mid$(PathName, 3)
    hFile = CreateFile(StrPtr("\\?\" & PathName), GENERIC_READ, FILE_SHARE_READ, 0, OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN, 0)
    If hFile <> INVALID_HANDLE_VALUE Then
        Dim FT(0 To 1) As FILETIME, ST As SYSTEMTIME
        GetFileTime hFile, 0, 0, VarPtr(FT(0))
        FileTimeToLocalFileTime VarPtr(FT(0)), VarPtr(FT(1))
        FileTimeToSystemTime VarPtr(FT(1)), VarPtr(ST)
        FileDateTime = DateSerial(ST.wYear, ST.wMonth, ST.wDay) + TimeSerial(ST.wHour, ST.wMinute, ST.wSecond)
        CloseHandle hFile
    Else
        Err.Raise Number:=53, Description:="File not found: '" & PathName & "'"
    End If
End Function

' (VB-Overwrite)
Public Function Command$()
    If InIDE() = False Then
        SysReAllocString VarPtr(Command$), PathGetArgs(GetCommandLine())
        Command$ = LTrim$(Command$)
    Else
        Command$ = VBA.Command$()
    End If
End Function

Public Function AppPath() As String
    If InIDE() = False Then
        Const MAX_PATH_W As Long = 32767
        Dim Buffer As String, RetVal As Long
        Buffer = String(MAX_PATH, vbNullChar)
        RetVal = GetModuleFileName(0, StrPtr(Buffer), MAX_PATH)
        If RetVal = MAX_PATH Then    ' Path > MAX_PATH
            Buffer = String(MAX_PATH_W, vbNullChar)
            RetVal = GetModuleFileName(0, StrPtr(Buffer), MAX_PATH_W)
        End If
        If RetVal > 0 Then
            Buffer = Left$(Buffer, RetVal)
            AppPath = Left$(Buffer, InStrRev(Buffer, "\"))
        Else
            AppPath = App.Path & IIf(Right$(App.Path, 1) = "\", "", "\")
        End If
    Else
        AppPath = App.Path & IIf(Right$(App.Path, 1) = "\", "", "\")
    End If
End Function

Public Function AppEXEName() As String
    If InIDE() = False Then
        Const MAX_PATH_W As Long = 32767
        Dim Buffer As String, RetVal As Long
        Buffer = String(MAX_PATH, vbNullChar)
        RetVal = GetModuleFileName(0, StrPtr(Buffer), MAX_PATH)
        If RetVal = MAX_PATH Then    ' Path > MAX_PATH
            Buffer = String(MAX_PATH_W, vbNullChar)
            RetVal = GetModuleFileName(0, StrPtr(Buffer), MAX_PATH_W)
        End If
        If RetVal > 0 Then
            Buffer = Left$(Buffer, RetVal)
            Buffer = Right$(Buffer, Len(Buffer) - InStrRev(Buffer, "\"))
            AppEXEName = Left$(Buffer, InStrRev(Buffer, ".") - 1)
        Else
            AppEXEName = App.EXEName
        End If
    Else
        AppEXEName = App.EXEName
    End If
End Function

Public Function AppMajor() As Integer
    If InIDE() = False Then
        With GetAppVersionInfo()
            AppMajor = .dwFileVersionMSHi
        End With
    Else
        AppMajor = App.Major
    End If
End Function

Public Function AppMinor() As Integer
    If InIDE() = False Then
        With GetAppVersionInfo()
            AppMinor = .dwFileVersionMSLo
        End With
    Else
        AppMinor = App.Minor
    End If
End Function

Public Function AppRevision() As Integer
    If InIDE() = False Then
        With GetAppVersionInfo()
            AppRevision = .dwFileVersionLSLo
        End With
    Else
        AppRevision = App.Revision
    End If
End Function

Private Function GetAppVersionInfo() As VS_FIXEDFILEINFO
    Static Done As Boolean, Value As VS_FIXEDFILEINFO
    If Done = False Then
        Const MAX_PATH_W As Long = 32767
        Dim Buffer As String, RetVal As Long
        Buffer = String(MAX_PATH, vbNullChar)
        RetVal = GetModuleFileName(0, StrPtr(Buffer), MAX_PATH)
        If RetVal = MAX_PATH Then    ' Path > MAX_PATH
            Buffer = String(MAX_PATH_W, vbNullChar)
            RetVal = GetModuleFileName(0, StrPtr(Buffer), MAX_PATH_W)
        End If
        If RetVal > 0 Then
            Dim ImagePath As String, Length As Long
            ImagePath = Left$(Buffer, RetVal)
            Length = GetFileVersionInfoSize(StrPtr(ImagePath), 0)
            If Length > 0 Then
                Dim DataBuffer() As Byte
                ReDim DataBuffer(0 To (Length - 1)) As Byte
                If GetFileVersionInfo(StrPtr(ImagePath), 0, Length, VarPtr(DataBuffer(0))) <> 0 Then
                    Dim hData As Long
                    If VerQueryValue(VarPtr(DataBuffer(0)), StrPtr("\"), hData, Length) <> 0 Then
                        If hData <> 0 Then CopyMemory Value, ByVal hData, LenB(Value)
                    End If
                End If
            End If
        End If
        Done = True
    End If
    LSet GetAppVersionInfo = Value
End Function

Public Sub SetClipboardText(ByRef Text As String)
    Const CF_UNICODETEXT As Long = 13
    Const GMEM_MOVEABLE As Long = &H2
    Dim Buffer As String, Length As Long
    Dim hMem As Long, lpMem As Long
    If OpenClipboard(0) <> 0 Then
        EmptyClipboard
        Buffer = Text & vbNullChar
        Length = LenB(Buffer)
        hMem = GlobalAlloc(GMEM_MOVEABLE, Length)
        If hMem <> 0 Then
            lpMem = GlobalLock(hMem)
            If lpMem <> 0 Then
                CopyMemory ByVal lpMem, ByVal StrPtr(Buffer), Length
                GlobalUnlock hMem
                SetClipboardData CF_UNICODETEXT, hMem
            End If
        End If
        CloseClipboard
    End If
End Sub

Public Function GetNumberGroupDigit() As String
    GetNumberGroupDigit = Mid$(FormatNumber(1000, 0, , , vbTrue), 2, 1)
    If GetNumberGroupDigit = "0" Then GetNumberGroupDigit = vbNullString
End Function

Public Function GetDecimalChar() As String
    GetDecimalChar = Mid$(CStr(1.1), 2, 1)
End Function

Public Function IsFormLoaded(ByVal FormName As String) As Boolean
    Dim i As Integer
    For i = 0 To Forms.Count - 1
        If StrComp(Forms(i).Name, FormName, vbTextCompare) = 0 Then
            IsFormLoaded = True
            Exit For
        End If
    Next i
End Function

Public Function GetWindowTitle(ByVal hWnd As Long) As String
    Dim Buffer As String
    Buffer = String(GetWindowTextLength(hWnd) + 1, vbNullChar)
    GetWindowText hWnd, StrPtr(Buffer), Len(Buffer)
    GetWindowTitle = Left$(Buffer, Len(Buffer) - 1)
End Function

Public Function GetWindowClassName(ByVal hWnd As Long) As String
    Dim Buffer As String, RetVal As Long
    Buffer = String(256, vbNullChar)
    RetVal = GetClassName(hWnd, StrPtr(Buffer), Len(Buffer))
    If RetVal <> 0 Then GetWindowClassName = Left$(Buffer, RetVal)
End Function

Public Sub CenterFormToScreen(ByVal Form As VB.Form, Optional ByVal RefForm As VB.Form)
    Const MONITOR_DEFAULTTOPRIMARY As Long = &H1
    If RefForm Is Nothing Then Set RefForm = Form
    Dim hMonitor As Long, MI As MONITORINFO, WndRect As RECT
    hMonitor = MonitorFromWindow(RefForm.hWnd, MONITOR_DEFAULTTOPRIMARY)
    MI.cbSize = LenB(MI)
    GetMonitorInfo hMonitor, MI
    GetWindowRect Form.hWnd, WndRect
    If TypeOf Form Is VB.MDIForm Then
        Dim MDIForm As VB.MDIForm
        Set MDIForm = Form
        MDIForm.Move (MI.RCMonitor.Left + (((MI.RCMonitor.Right - MI.RCMonitor.Left) - (WndRect.Right - WndRect.Left)) \ 2)) * (1440 / DPI_X()), (MI.RCMonitor.Top + (((MI.RCMonitor.Bottom - MI.RCMonitor.Top) - (WndRect.Bottom - WndRect.Top)) \ 2)) * (1440 / DPI_Y())
    Else
        Form.Move (MI.RCMonitor.Left + (((MI.RCMonitor.Right - MI.RCMonitor.Left) - (WndRect.Right - WndRect.Left)) \ 2)) * (1440 / DPI_X()), (MI.RCMonitor.Top + (((MI.RCMonitor.Bottom - MI.RCMonitor.Top) - (WndRect.Bottom - WndRect.Top)) \ 2)) * (1440 / DPI_Y())
    End If
End Sub

Public Sub FlashForm(ByVal Form As VB.Form)
    Const FLASHW_CAPTION As Long = &H1, FLASHW_TRAY As Long = &H2, FLASHW_TIMERNOFG As Long = &HC
    Dim FWI As FLASHWINFO
    With FWI
        .cbSize = LenB(FWI)
        .dwFlags = FLASHW_CAPTION Or FLASHW_TRAY Or FLASHW_TIMERNOFG
        .hWnd = Form.hWnd
        .dwTimeout = 0    ' Default cursor blink rate
        .uCount = 0
    End With
    FlashWindowEx FWI
End Sub

Public Function GetFormTitleBarHeight(ByVal Form As VB.Form) As Single
    Const SM_CYCAPTION As Long = 4, SM_CYMENU As Long = 15
    Const SM_CYSIZEFRAME As Long = 33, SM_CYFIXEDFRAME As Long = 8
    Dim CY As Long
    CY = GetSystemMetrics(SM_CYCAPTION)
    If GetMenu(Form.hWnd) <> 0 Then CY = CY + GetSystemMetrics(SM_CYMENU)
    Select Case Form.BorderStyle
        Case vbSizable, vbSizableToolWindow
            CY = CY + GetSystemMetrics(SM_CYSIZEFRAME)
        Case vbFixedSingle, vbFixedDialog, vbFixedToolWindow
            CY = CY + GetSystemMetrics(SM_CYFIXEDFRAME)
    End Select
    If CY > 0 Then GetFormTitleBarHeight = Form.ScaleY(CY, vbPixels, Form.ScaleMode)
End Function

Public Function GetFormNonScaleHeight(ByVal Form As VB.Form) As Single
    Const SM_CYCAPTION As Long = 4, SM_CYMENU As Long = 15
    Const SM_CYSIZEFRAME As Long = 33, SM_CYFIXEDFRAME As Long = 8
    Dim CY As Long
    CY = GetSystemMetrics(SM_CYCAPTION)
    If GetMenu(Form.hWnd) <> 0 Then CY = CY + GetSystemMetrics(SM_CYMENU)
    Select Case Form.BorderStyle
        Case vbSizable, vbSizableToolWindow
            CY = CY + (GetSystemMetrics(SM_CYSIZEFRAME) * 2)
        Case vbFixedSingle, vbFixedDialog, vbFixedToolWindow
            CY = CY + (GetSystemMetrics(SM_CYFIXEDFRAME) * 2)
    End Select
    If CY > 0 Then GetFormNonScaleHeight = Form.ScaleY(CY, vbPixels, Form.ScaleMode)
End Function

Public Sub SetWindowRedraw(ByVal hWnd As Long, ByVal Enabled As Boolean)
    Const WM_SETREDRAW As Long = &HB
    SendMessage hWnd, WM_SETREDRAW, IIf(Enabled = True, 1, 0), ByVal 0&
    If Enabled = True Then
        Const RDW_UPDATENOW As Long = &H100, RDW_INVALIDATE As Long = &H1, RDW_ERASE As Long = &H4, RDW_ALLCHILDREN As Long = &H80
        RedrawWindow hWnd, 0, 0, RDW_UPDATENOW Or RDW_INVALIDATE Or RDW_ERASE Or RDW_ALLCHILDREN
    End If
End Sub

Public Function GetWindowsDir() As String
    Static Done As Boolean, Value As String
    If Done = False Then
        Dim Buffer As String
        Buffer = String(MAX_PATH, vbNullChar)
        If GetSystemWindowsDirectory(StrPtr(Buffer), MAX_PATH) <> 0 Then
            Value = Left$(Buffer, InStr(Buffer, vbNullChar) - 1)
            Value = Value & IIf(Right$(Value, 1) = "\", "", "\")
        End If
        Done = True
    End If
    GetWindowsDir = Value
End Function

Public Function GetSystemDir() As String
    Static Done As Boolean, Value As String
    If Done = False Then
        Dim Buffer As String
        Buffer = String(MAX_PATH, vbNullChar)
        If GetSystemDirectory(StrPtr(Buffer), MAX_PATH) <> 0 Then
            Value = Left$(Buffer, InStr(Buffer, vbNullChar) - 1)
            Value = Value & IIf(Right$(Value, 1) = "\", "", "\")
        End If
        Done = True
    End If
    GetSystemDir = Value
End Function

Public Function GetShiftState() As ShiftConstants
    GetShiftState = (-vbShiftMask * KeyPressed(vbKeyShift))
    GetShiftState = GetShiftState Or (-vbCtrlMask * KeyPressed(vbKeyControl))
    GetShiftState = GetShiftState Or (-vbAltMask * KeyPressed(vbKeyMenu))
End Function

Public Function GetMouseState() As MouseButtonConstants
    Const SM_SWAPBUTTON As Long = 23
    ' GetAsyncKeyState requires a mapping of physical mouse buttons to logical mouse buttons.
    GetMouseState = (-vbLeftButton * KeyPressed(IIf(GetSystemMetrics(SM_SWAPBUTTON) = 0, vbLeftButton, vbRightButton)))
    GetMouseState = GetMouseState Or (-vbRightButton * KeyPressed(IIf(GetSystemMetrics(SM_SWAPBUTTON) = 0, vbRightButton, vbLeftButton)))
    GetMouseState = GetMouseState Or (-vbMiddleButton * KeyPressed(vbMiddleButton))
End Function

Public Function KeyToggled(ByVal KeyCode As KeyCodeConstants) As Boolean
    KeyToggled = CBool(LoByte(GetKeyState(KeyCode)) = 1)
End Function

Public Function KeyPressed(ByVal KeyCode As KeyCodeConstants) As Boolean
    KeyPressed = CBool((GetAsyncKeyState(KeyCode) And &H8000&) = &H8000&)
End Function

Public Function UTF16_To_UTF8(ByRef Source As String) As Byte()
    Const CP_UTF8 As Long = 65001
    Dim Length As Long, Pointer As Long, Size As Long
    Length = Len(Source)
    Pointer = StrPtr(Source)
    Size = WideCharToMultiByte(CP_UTF8, 0, Pointer, Length, 0, 0, 0, 0)
    If Size > 0 Then
        Dim Buffer() As Byte
        ReDim Buffer(0 To Size - 1) As Byte
        WideCharToMultiByte CP_UTF8, 0, Pointer, Length, VarPtr(Buffer(0)), Size, 0, 0
        UTF16_To_UTF8 = Buffer()
    End If
End Function

Public Function UTF8_To_UTF16(ByRef Source() As Byte) As String
    If (0 / 1) + (Not Not Source()) = 0 Then Exit Function
    Const CP_UTF8 As Long = 65001
    Dim Size As Long, Pointer As Long, Length As Long
    Size = UBound(Source) - LBound(Source) + 1
    Pointer = VarPtr(Source(LBound(Source)))
    Length = MultiByteToWideChar(CP_UTF8, 0, Pointer, Size, 0, 0)
    If Length > 0 Then
        UTF8_To_UTF16 = Space$(Length)
        MultiByteToWideChar CP_UTF8, 0, Pointer, Size, StrPtr(UTF8_To_UTF16), Length
    End If
End Function

Public Function UnsignedSub(ByVal Start As Long, ByVal Decr As Long) As Long
    UnsignedSub = ((Start And &H7FFFFFFF) - (Decr And &H7FFFFFFF)) Xor ((Start Xor Decr) And &H80000000)
End Function

Public Function CULngToLng(ByVal Value As Double) As Long
    Const OFFSET_4 As Double = 4294967296#
    Const MAXINT_4 As Long = 2147483647
    If Value < 0 Or Value >= OFFSET_4 Then Err.Raise 6
    If Value <= MAXINT_4 Then
        CULngToLng = Value
    Else
        CULngToLng = Value - OFFSET_4
    End If
End Function

Public Function PictureFromByteStream(ByRef ByteStream As Variant) As IPictureDisp
    Const GMEM_MOVEABLE As Long = &H2
    Dim IID As CLSID, Stream As IUnknown, NewPicture As IPicture
    Dim b() As Byte, ByteCount As Long
    Dim hMem As Long, lpMem As Long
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
    If VarType(ByteStream) = (vbArray + vbByte) Then
        b() = ByteStream
        ByteCount = (UBound(b()) - LBound(b())) + 1
        hMem = GlobalAlloc(GMEM_MOVEABLE, ByteCount)
        If hMem <> 0 Then
            lpMem = GlobalLock(hMem)
            If lpMem <> 0 Then
                CopyMemory ByVal lpMem, b(LBound(b())), ByteCount
                GlobalUnlock hMem
                If CreateStreamOnHGlobal(hMem, 1, Stream) = 0 Then
                    If OleLoadPicture(Stream, ByteCount, 0, IID, NewPicture) = 0 Then Set PictureFromByteStream = NewPicture
                End If
            End If
        End If
    End If
End Function
