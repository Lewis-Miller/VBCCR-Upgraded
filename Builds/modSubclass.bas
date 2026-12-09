Attribute VB_Name = "modSubclass"
Option Explicit

' Standalone, IDE-safe Win32 subclasser using comctl32 SetWindowSubclass.
' Zero dependencies on external modules or typelibs:
'   - In compiled builds, subclasses point straight to SubclassProc (zero thunks/asm).
'   - In the VB6 IDE, a 69-byte x86 stub checks vba6.dll!EbMode before touching VB6 code
'     so hitting Stop (EbMode = 0) or pausing at a breakpoint (EbMode = 2) never crashes the IDE.

Private Const WM_NCDESTROY As Long = &H82
Private Const TME_LEAVE As Long = &H2
Private Const MEM_COMMIT As Long = &H1000
Private Const PAGE_EXECUTE_READ As Long = &H20
Private Const PAGE_EXECUTE_READWRITE As Long = &H40

Private Type TRACKMOUSEEVENT_API
    cbSize As Long
    dwFlags As Long
    hWndTrack As Long
    dwHoverTime As Long
End Type

' __vbaObjSetAddref safely turns an ObjPtr back into a real COM interface ref with AddRef.
Private Declare Function PtrToObj Lib "msvbvm60.dll" Alias "__vbaObjSetAddref" (ByRef Destination As Any, ByVal lpObject As Long) As Long

' Use permanent ordinals #410-#413 because unmanifested comctl32.dll v5.82 exports GetWindowSubclass (#411) by ordinal only.
Private Declare Function SetWindowSubclass Lib "comctl32.dll" Alias "#410" (ByVal hWnd As Long, ByVal pfnSubclass As Long, ByVal uIdSubclass As Long, ByVal dwRefData As Long) As Long
Private Declare Function GetWindowSubclass Lib "comctl32.dll" Alias "#411" (ByVal hWnd As Long, ByVal pfnSubclass As Long, ByVal uIdSubclass As Long, ByRef pdwRefData As Long) As Long
Private Declare Function RemoveWindowSubclass Lib "comctl32.dll" Alias "#412" (ByVal hWnd As Long, ByVal pfnSubclass As Long, ByVal uIdSubclass As Long) As Long
Private Declare Function DefSubclassProc Lib "comctl32.dll" Alias "#413" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private Declare Function TrackMouseEventAPI Lib "user32" Alias "TrackMouseEvent" (ByRef lpEventTrack As TRACKMOUSEEVENT_API) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long

Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As Long) As Long
Private Declare Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As Long) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function GetProcAddressOrd Lib "kernel32" Alias "GetProcAddress" (ByVal hModule As Long, ByVal lpProcName As Long) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocType As Long, ByVal flProtect As Long) As Long
Private Declare Function VirtualProtect Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flNewProtect As Long, ByRef lpflOldProtect As Long) As Long
Private Declare Function FlushInstructionCache Lib "kernel32" (ByVal hProcess As Long, ByVal lpBaseAddress As Long, ByVal dwSize As Long) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

Private m_CallbackPtr As Long
Private m_DesignCallbackPtr As Long

' Hooks a window and routes its messages to Target.WndProc.
' Uses ObjPtr(Target) as uIdSubclass so multiple listeners can share the same hWnd without colliding.
Public Function SubclassAttach(ByVal hWnd As Long, _
                               ByVal Target As IWinSubclass, _
                               Optional ByVal dwRefData As Long = 0, _
                               Optional ByVal DesignMode As Boolean = False) As Boolean

    Dim pProc As Long

    If hWnd = 0 Or Target Is Nothing Then Exit Function
    If IsWindow(hWnd) = 0 Then Exit Function

    pProc = GetCallbackProc(DesignMode)
    If pProc = 0 Then Exit Function

    SubclassAttach = (SetWindowSubclass(hWnd, pProc, ObjPtr(Target), dwRefData) <> 0)

End Function

' Unhooks the target object from hWnd (safe to call even if WM_NCDESTROY already cleaned it up).
Public Function SubclassDetach(ByVal hWnd As Long, ByVal Target As IWinSubclass) As Boolean

    Dim objPtrTarget As Long
    Dim blnRemoved As Boolean

    If hWnd = 0 Or Target Is Nothing Then Exit Function

    objPtrTarget = ObjPtr(Target)
    If m_CallbackPtr <> 0 Then
        If RemoveWindowSubclass(hWnd, m_CallbackPtr, objPtrTarget) <> 0 Then blnRemoved = True
    End If
    If m_DesignCallbackPtr <> 0 Then
        If RemoveWindowSubclass(hWnd, m_DesignCallbackPtr, objPtrTarget) <> 0 Then blnRemoved = True
    End If

    SubclassDetach = blnRemoved

End Function

' Returns True if Target is currently attached to hWnd via this subclasser.
Public Function SubclassIsAttached(ByVal hWnd As Long, ByVal Target As IWinSubclass) As Boolean

    Dim objPtrTarget As Long
    Dim lngRefData As Long

    If hWnd = 0 Or Target Is Nothing Then Exit Function

    objPtrTarget = ObjPtr(Target)
    If m_CallbackPtr <> 0 Then
        If GetWindowSubclass(hWnd, m_CallbackPtr, objPtrTarget, lngRefData) <> 0 Then
            SubclassIsAttached = True
            Exit Function
        End If
    End If
    If m_DesignCallbackPtr <> 0 Then
        If GetWindowSubclass(hWnd, m_DesignCallbackPtr, objPtrTarget, lngRefData) <> 0 Then
            SubclassIsAttached = True
        End If
    End If

End Function

' Retrieves the dwRefData currently associated with Target on hWnd.
Public Function SubclassGetRefData(ByVal hWnd As Long, _
                                   ByVal Target As IWinSubclass, _
                                   ByRef dwRefData As Long) As Boolean

    Dim objPtrTarget As Long

    If hWnd = 0 Or Target Is Nothing Then Exit Function

    objPtrTarget = ObjPtr(Target)
    If m_CallbackPtr <> 0 Then
        If GetWindowSubclass(hWnd, m_CallbackPtr, objPtrTarget, dwRefData) <> 0 Then
            SubclassGetRefData = True
            Exit Function
        End If
    End If
    If m_DesignCallbackPtr <> 0 Then
        If GetWindowSubclass(hWnd, m_DesignCallbackPtr, objPtrTarget, dwRefData) <> 0 Then
            SubclassGetRefData = True
        End If
    End If

End Function

' Forwards a message to the next handler in the subclass chain.
Public Function SubclassDefault(ByVal hWnd As Long, _
                                ByVal wMsg As Long, _
                                ByVal wParam As Long, _
                                ByVal lParam As Long) As Long

    SubclassDefault = DefSubclassProc(hWnd, wMsg, wParam, lParam)

End Function

' Asks Windows to send a one-shot WM_MOUSELEAVE when the cursor leaves hWnd.
Public Function SubclassRequestMouseLeave(ByVal hWnd As Long) As Boolean

    Dim tme As TRACKMOUSEEVENT_API

    If hWnd = 0 Then Exit Function
    tme.cbSize = LenB(tme)
    tme.dwFlags = TME_LEAVE
    tme.hWndTrack = hWnd
    SubclassRequestMouseLeave = (TrackMouseEventAPI(tme) <> 0)

End Function

' Central window proc called by comctl32 (directly in compiled EXEs, or via the IDE guard thunk in VB6 IDE).
Private Function SubclassProc(ByVal hWnd As Long, _
                              ByVal wMsg As Long, _
                              ByVal wParam As Long, _
                              ByVal lParam As Long, _
                              ByVal uIdSubclass As Long, _
                              ByVal dwRefData As Long) As Long

    Dim objTarget As IWinSubclass
    Dim blnHandled As Boolean
    Dim lngResult As Long

    If uIdSubclass <> 0 Then
        On Error Resume Next
        PtrToObj objTarget, uIdSubclass
        If Not objTarget Is Nothing Then
            lngResult = objTarget.WndProc(hWnd, wMsg, wParam, lParam, dwRefData, blnHandled)
            ' Release our temporary reference before any potential teardown below.
            Set objTarget = Nothing
        End If
        On Error GoTo 0
    End If

    If blnHandled Then
        SubclassProc = lngResult
    Else
        SubclassProc = DefSubclassProc(hWnd, wMsg, wParam, lParam)
    End If

    ' Auto-unhook on WM_NCDESTROY so a closed window never leaks a subclass slot.
    If wMsg = WM_NCDESTROY Then
        If uIdSubclass <> 0 Then
            If m_CallbackPtr <> 0 Then RemoveWindowSubclass hWnd, m_CallbackPtr, uIdSubclass
            If m_DesignCallbackPtr <> 0 Then RemoveWindowSubclass hWnd, m_DesignCallbackPtr, uIdSubclass
        End If
    End If

End Function

' Picks either an IDE-safe x86 stub (IDE only) or direct AddressOf SubclassProc (compiled builds).
Private Function GetCallbackProc(ByVal IsDesignMode As Boolean) As Long

    If InIDE() Then
        If IsDesignMode Then
            If m_DesignCallbackPtr = 0 Then
                m_DesignCallbackPtr = BuildDesignIDEThunk(ProcPtr(AddressOf SubclassProc))
            End If
            GetCallbackProc = m_DesignCallbackPtr
            Exit Function
        Else
            If m_CallbackPtr = 0 Then
                m_CallbackPtr = BuildIDEThunk(ProcPtr(AddressOf SubclassProc))
            End If
            If m_CallbackPtr <> 0 Then
                GetCallbackProc = m_CallbackPtr
                Exit Function
            End If
        End If
    End If

    If m_CallbackPtr = 0 Then m_CallbackPtr = ProcPtr(AddressOf SubclassProc)
    GetCallbackProc = m_CallbackPtr

End Function

' Builds a 69-byte stdcall wrapper that calls vba6.dll!EbMode before touching VB6 p-code:
'   EbMode = 1 (running) -> tail-jumps to SubclassProc
'   EbMode = 2 (break)   -> skips VB6 code and forwards straight to DefSubclassProc
'   EbMode = 0 (stopped) -> calls RemoveWindowSubclass(hWnd, pThunk, uId) then DefSubclassProc
Private Function BuildIDEThunk(ByVal pVBProc As Long) As Long

    Dim hVba As Long
    Dim hComCtl As Long
    Dim pEbMode As Long
    Dim pRemove As Long
    Dim pDefProc As Long
    Dim pThunk As Long
    Dim buf(0 To 68) As Byte
    Dim pos As Long
    Dim i As Long
    Dim lngOldProt As Long

    If pVBProc = 0 Then Exit Function

    hVba = GetModuleHandleW(StrPtr("vba6.dll"))
    If hVba = 0 Then Exit Function
    pEbMode = GetProcAddress(hVba, "EbMode")
    If pEbMode = 0 Then Exit Function

    hComCtl = GetModuleHandleW(StrPtr("comctl32.dll"))
    If hComCtl = 0 Then hComCtl = LoadLibraryW(StrPtr("comctl32.dll"))
    If hComCtl = 0 Then Exit Function

    pRemove = GetProcAddress(hComCtl, "RemoveWindowSubclass")
    If pRemove = 0 Then pRemove = GetProcAddressOrd(hComCtl, 412&)
    pDefProc = GetProcAddress(hComCtl, "DefSubclassProc")
    If pDefProc = 0 Then pDefProc = GetProcAddressOrd(hComCtl, 413&)
    If pRemove = 0 Or pDefProc = 0 Then Exit Function

    pThunk = VirtualAlloc(0&, 69, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
    If pThunk = 0 Then Exit Function

    pos = 0
    ' mov eax, pEbMode : call eax
    AppendByte buf, pos, &HB8: AppendLong buf, pos, pEbMode
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &HD0
    ' cmp eax, 1 : jne +7 (to NotRunning at offset 19)
    AppendByte buf, pos, &H83: AppendByte buf, pos, &HF8: AppendByte buf, pos, &H1
    AppendByte buf, pos, &H75: AppendByte buf, pos, &H7
    ' mov eax, pVBProc : jmp eax
    AppendByte buf, pos, &HB8: AppendLong buf, pos, pVBProc
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &HE0
    ' NotRunning (19): test eax, eax : jne +20 (skip unhook in Break mode, jump to CallDefault at 43)
    AppendByte buf, pos, &H85: AppendByte buf, pos, &HC0
    AppendByte buf, pos, &H75: AppendByte buf, pos, &H14
    ' Stop mode (23): push [esp+20] (uIdSubclass); push pThunk; push [esp+12] (hWnd)
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &H74: AppendByte buf, pos, &H24: AppendByte buf, pos, &H14
    AppendByte buf, pos, &H68: AppendLong buf, pos, pThunk
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &H74: AppendByte buf, pos, &H24: AppendByte buf, pos, &HC
    ' mov eax, pRemove : call eax
    AppendByte buf, pos, &HB8: AppendLong buf, pos, pRemove
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &HD0
    ' CallDefault (43): copy lParam, wParam, uMsg, hWnd (each at [esp+16] as esp shifts -4 per push)
    For i = 1 To 4
        AppendByte buf, pos, &HFF: AppendByte buf, pos, &H74: AppendByte buf, pos, &H24: AppendByte buf, pos, &H10
    Next i
    ' mov eax, pDefProc : call eax : ret 24
    AppendByte buf, pos, &HB8: AppendLong buf, pos, pDefProc
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &HD0
    AppendByte buf, pos, &HC2: AppendByte buf, pos, &H18: AppendByte buf, pos, &H0

    CopyMemory ByVal pThunk, buf(0), 69
    VirtualProtect pThunk, 69, PAGE_EXECUTE_READ, lngOldProt
    FlushInstructionCache GetCurrentProcess(), pThunk, 69

    BuildIDEThunk = pThunk

End Function

' Builds a 75-byte stdcall wrapper for design-time UserControl subclasses:
'   WM_NCDESTROY                                  -> unhooks via RemoveWindowSubclass and forwards to DefSubclassProc
'   EbMode = 0 (design) or 1 (sync designer call) -> tail-jumps to SubclassProc
'   EbMode = 2 (break)                            -> forwards straight to DefSubclassProc without unhooking
Private Function BuildDesignIDEThunk(ByVal pVBProc As Long) As Long

    Dim hVba As Long
    Dim hComCtl As Long
    Dim pEbMode As Long
    Dim pRemove As Long
    Dim pDefProc As Long
    Dim pThunk As Long
    Dim buf(0 To 74) As Byte
    Dim pos As Long
    Dim i As Long
    Dim lngOldProt As Long

    If pVBProc = 0 Then Exit Function

    hVba = GetModuleHandleW(StrPtr("vba6.dll"))
    If hVba = 0 Then Exit Function
    pEbMode = GetProcAddress(hVba, "EbMode")
    If pEbMode = 0 Then Exit Function

    hComCtl = GetModuleHandleW(StrPtr("comctl32.dll"))
    If hComCtl = 0 Then hComCtl = LoadLibraryW(StrPtr("comctl32.dll"))
    If hComCtl = 0 Then Exit Function

    pRemove = GetProcAddress(hComCtl, "RemoveWindowSubclass")
    If pRemove = 0 Then pRemove = GetProcAddressOrd(hComCtl, 412&)
    pDefProc = GetProcAddress(hComCtl, "DefSubclassProc")
    If pDefProc = 0 Then pDefProc = GetProcAddressOrd(hComCtl, 413&)
    If pRemove = 0 Or pDefProc = 0 Then Exit Function

    pThunk = VirtualAlloc(0&, 75, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
    If pThunk = 0 Then Exit Function

    pos = 0
    ' cmp dword ptr [esp+8], 0x82 (WM_NCDESTROY) : je +19 (to Unhook at offset 29) (0..9)
    AppendByte buf, pos, &H81: AppendByte buf, pos, &H7C: AppendByte buf, pos, &H24: AppendByte buf, pos, &H8
    AppendLong buf, pos, WM_NCDESTROY
    AppendByte buf, pos, &H74: AppendByte buf, pos, &H13
    ' mov eax, pEbMode : call eax (10..16)
    AppendByte buf, pos, &HB8: AppendLong buf, pos, pEbMode
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &HD0
    ' cmp eax, 2 : je +27 (to CallDefault at offset 49) (17..21)
    AppendByte buf, pos, &H83: AppendByte buf, pos, &HF8: AppendByte buf, pos, &H2
    AppendByte buf, pos, &H74: AppendByte buf, pos, &H1B
    ' mov eax, pVBProc : jmp eax (22..28)
    AppendByte buf, pos, &HB8: AppendLong buf, pos, pVBProc
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &HE0
    ' Unhook (29..48): push [esp+20] (uIdSubclass); push pThunk; push [esp+12] (hWnd); call pRemove
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &H74: AppendByte buf, pos, &H24: AppendByte buf, pos, &H14
    AppendByte buf, pos, &H68: AppendLong buf, pos, pThunk
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &H74: AppendByte buf, pos, &H24: AppendByte buf, pos, &HC
    AppendByte buf, pos, &HB8: AppendLong buf, pos, pRemove
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &HD0
    ' CallDefault (49..74): copy lParam, wParam, uMsg, hWnd; call pDefProc; ret 24
    For i = 1 To 4
        AppendByte buf, pos, &HFF: AppendByte buf, pos, &H74: AppendByte buf, pos, &H24: AppendByte buf, pos, &H10
    Next i
    AppendByte buf, pos, &HB8: AppendLong buf, pos, pDefProc
    AppendByte buf, pos, &HFF: AppendByte buf, pos, &HD0
    AppendByte buf, pos, &HC2: AppendByte buf, pos, &H18: AppendByte buf, pos, &H0

    CopyMemory ByVal pThunk, buf(0), 75
    VirtualProtect pThunk, 75, PAGE_EXECUTE_READ, lngOldProt
    FlushInstructionCache GetCurrentProcess(), pThunk, 75

    BuildDesignIDEThunk = pThunk

End Function

Private Sub AppendByte(ByRef buf() As Byte, ByRef pos As Long, ByVal Value As Byte)
    buf(pos) = Value
    pos = pos + 1
End Sub

Private Sub AppendLong(ByRef buf() As Byte, ByRef pos As Long, ByVal Value As Long)
    CopyMemory buf(pos), Value, 4
    pos = pos + 4
End Sub

Private Function ProcPtr(ByVal lpAddr As Long) As Long
    ProcPtr = lpAddr
End Function

' Debug.Assert is stripped out of compiled builds, so bInIDE only ever flips True inside the IDE.
Private Function MakeTrue(ByRef bValue As Boolean) As Boolean
    bValue = True
    MakeTrue = True
End Function

Private Function InIDE() As Boolean
    Static bInit As Boolean
    Static bInIDE As Boolean
    If Not bInit Then
        bInit = True
        Debug.Assert MakeTrue(bInIDE)
    End If
    InIDE = bInIDE
End Function
