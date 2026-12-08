Attribute VB_Name = "CommonDialogBase"
Option Explicit

' Callback and hook helpers required only when a project uses CommonDialog.cls.

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Type TMSG
    hWnd As Long
    Message As Long
    wParam As Long
    lParam As Long
    Time As Long
    PT As POINTAPI
End Type

Private Type CLSID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Declare Function PtrToObj Lib "msvbvm60.dll" Alias "__vbaObjSetAddref" (ByRef Destination As Any, ByVal lpObject As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function CoTaskMemAlloc Lib "ole32" (ByVal cBytes As Long) As Long
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal hMem As Long)
Private Declare Function SetProp Lib "user32" Alias "SetPropW" (ByVal hWnd As Long, ByVal lpString As Long, ByVal hData As Long) As Long
Private Declare Function GetProp Lib "user32" Alias "GetPropW" (ByVal hWnd As Long, ByVal lpString As Long) As Long
Private Declare Function RemoveProp Lib "user32" Alias "RemovePropW" (ByVal hWnd As Long, ByVal lpString As Long) As Long
Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExW" (ByVal IDHook As Long, ByVal lpfn As Long, ByVal hMod As Long, ByVal dwThreadID As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long
Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function IsDialogMessage Lib "user32" Alias "IsDialogMessageW" (ByVal hDlg As Long, ByRef lpMsg As TMSG) As Long

Private Const WM_NCDESTROY As Long = &H82
Private Const WM_INITDIALOG As Long = &H110
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_POINTER As Long = &H80004003
Private Const S_FALSE As Long = &H1
Private Const S_OK As Long = &H0

Private CdlPDEXVTableIPDCB(0 To 5) As Long
Private CdlFRHookHandle As Long
Private CdlFRDialogHandle() As Long, CdlFRDialogCount As Long

Public Function ComCtlsCdlOFN1CallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Const PROP_NAME As String = "ComCtlsCdlOFN1CallbackProcCustData"
    Dim lCustData As Long, blnHandled As Boolean
    If wMsg <> WM_INITDIALOG Then
        lCustData = GetProp(hDlg, StrPtr(PROP_NAME))
    Else
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 64), 4
        SetProp hDlg, StrPtr(PROP_NAME), lCustData
    End If
    If lCustData <> 0 Then
        Dim This As IWinSubclass
        Set This = ObjFromPtr(lCustData)
        If Not This Is Nothing Then ComCtlsCdlOFN1CallbackProc = This.WndProc(hDlg, wMsg, wParam, lParam, -1, blnHandled)
    End If
    If wMsg = WM_NCDESTROY Then RemoveProp hDlg, StrPtr(PROP_NAME)
End Function

Public Function ComCtlsCdlOFN1CallbackProcOldStyle(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Const PROP_NAME As String = "ComCtlsCdlOFN1CallbackProcOldStyleCustData"
    Dim lCustData As Long, blnHandled As Boolean
    If wMsg <> WM_INITDIALOG Then
        lCustData = GetProp(hDlg, StrPtr(PROP_NAME))
    Else
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 64), 4
        SetProp hDlg, StrPtr(PROP_NAME), lCustData
    End If
    If lCustData <> 0 Then
        Dim This As IWinSubclass
        Set This = ObjFromPtr(lCustData)
        If Not This Is Nothing Then ComCtlsCdlOFN1CallbackProcOldStyle = This.WndProc(hDlg, wMsg, wParam, lParam, -1001, blnHandled)
    End If
    If wMsg = WM_NCDESTROY Then RemoveProp hDlg, StrPtr(PROP_NAME)
End Function

Public Function ComCtlsCdlOFN2CallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Const PROP_NAME As String = "ComCtlsCdlOFN2CallbackProcCustData"
    Dim lCustData As Long, blnHandled As Boolean
    If wMsg <> WM_INITDIALOG Then
        lCustData = GetProp(hDlg, StrPtr(PROP_NAME))
    Else
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 64), 4
        SetProp hDlg, StrPtr(PROP_NAME), lCustData
    End If
    If lCustData <> 0 Then
        Dim This As IWinSubclass
        Set This = ObjFromPtr(lCustData)
        If Not This Is Nothing Then ComCtlsCdlOFN2CallbackProc = This.WndProc(hDlg, wMsg, wParam, lParam, -2, blnHandled)
    End If
    If wMsg = WM_NCDESTROY Then RemoveProp hDlg, StrPtr(PROP_NAME)
End Function

Public Function ComCtlsCdlOFN2CallbackProcOldStyle(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Const PROP_NAME As String = "ComCtlsCdlOFN2CallbackProcOldStyleCustData"
    Dim lCustData As Long, blnHandled As Boolean
    If wMsg <> WM_INITDIALOG Then
        lCustData = GetProp(hDlg, StrPtr(PROP_NAME))
    Else
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 64), 4
        SetProp hDlg, StrPtr(PROP_NAME), lCustData
    End If
    If lCustData <> 0 Then
        Dim This As IWinSubclass
        Set This = ObjFromPtr(lCustData)
        If Not This Is Nothing Then ComCtlsCdlOFN2CallbackProcOldStyle = This.WndProc(hDlg, wMsg, wParam, lParam, -1002, blnHandled)
    End If
    If wMsg = WM_NCDESTROY Then RemoveProp hDlg, StrPtr(PROP_NAME)
End Function

Public Function ComCtlsCdlCCCallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Const PROP_NAME As String = "ComCtlsCdlCCCallbackProcCustData"
    Dim lCustData As Long, blnHandled As Boolean
    If wMsg <> WM_INITDIALOG Then
        lCustData = GetProp(hDlg, StrPtr(PROP_NAME))
    Else
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 24), 4
        SetProp hDlg, StrPtr(PROP_NAME), lCustData
    End If
    If lCustData <> 0 Then
        Dim This As IWinSubclass
        Set This = ObjFromPtr(lCustData)
        If Not This Is Nothing Then ComCtlsCdlCCCallbackProc = This.WndProc(hDlg, wMsg, wParam, lParam, -3, blnHandled)
    End If
    If wMsg = WM_NCDESTROY Then RemoveProp hDlg, StrPtr(PROP_NAME)
End Function

Public Function ComCtlsCdlCFCallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Const PROP_NAME As String = "ComCtlsCdlCFCallbackProcCustData"
    Dim lCustData As Long, blnHandled As Boolean
    If wMsg <> WM_INITDIALOG Then
        lCustData = GetProp(hDlg, StrPtr(PROP_NAME))
    Else
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 28), 4
        SetProp hDlg, StrPtr(PROP_NAME), lCustData
    End If
    If lCustData <> 0 Then
        Dim This As IWinSubclass
        Set This = ObjFromPtr(lCustData)
        If Not This Is Nothing Then ComCtlsCdlCFCallbackProc = This.WndProc(hDlg, wMsg, wParam, lParam, -4, blnHandled)
    End If
    If wMsg = WM_NCDESTROY Then RemoveProp hDlg, StrPtr(PROP_NAME)
End Function

Public Function ComCtlsCdlPDCallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    If wMsg = WM_INITDIALOG Then
        Dim lCustData As Long, blnHandled As Boolean
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 38), 4
        If lCustData <> 0 Then
            Dim This As IWinSubclass
            Set This = ObjFromPtr(lCustData)
            If Not This Is Nothing Then ComCtlsCdlPDCallbackProc = This.WndProc(hDlg, wMsg, wParam, lParam, -5, blnHandled)
        End If
    End If
End Function

Public Function ComCtlsCdlPDEXCallbackPtr(ByVal This As IWinSubclass) As Long
    If This Is Nothing Then Exit Function
    Dim VTableData(0 To 2) As Long
    VTableData(0) = GetVTableIPDCB()
    VTableData(1) = 0    ' RefCount is managed by PrintDlgEx via AddRef/Release
    VTableData(2) = ObjPtr(This)
    Dim hMem As Long
    hMem = CoTaskMemAlloc(12)
    If hMem <> 0 Then
        CopyMemory ByVal hMem, VTableData(0), 12
        ComCtlsCdlPDEXCallbackPtr = hMem
    End If
End Function

Private Function GetVTableIPDCB() As Long
    If CdlPDEXVTableIPDCB(0) = 0 Then
        CdlPDEXVTableIPDCB(0) = ProcPtr(AddressOf IPDCB_QueryInterface)
        CdlPDEXVTableIPDCB(1) = ProcPtr(AddressOf IPDCB_AddRef)
        CdlPDEXVTableIPDCB(2) = ProcPtr(AddressOf IPDCB_Release)
        CdlPDEXVTableIPDCB(3) = ProcPtr(AddressOf IPDCB_InitDone)
        CdlPDEXVTableIPDCB(4) = ProcPtr(AddressOf IPDCB_SelectionChange)
        CdlPDEXVTableIPDCB(5) = ProcPtr(AddressOf IPDCB_HandleMessage)
    End If
    GetVTableIPDCB = VarPtr(CdlPDEXVTableIPDCB(0))
End Function

Private Function IPDCB_QueryInterface(ByVal Ptr As Long, ByRef IID As CLSID, ByRef pvObj As Long) As Long
    If VarPtr(pvObj) = 0 Then
        IPDCB_QueryInterface = E_POINTER
        Exit Function
    End If
    pvObj = 0
    ' IID_IUnknown             = {00000000-0000-0000-C000-000000000046}
    ' IID_IPrintDialogCallback = {5852A2C3-6530-11D1-B6A3-0000F8757BF9}
    If IID.Data1 = &H5852A2C3 And IID.Data2 = &H6530 And IID.Data3 = &H11D1 Then
        If IID.Data4(0) = &HB6 And IID.Data4(1) = &HA3 And IID.Data4(2) = &H0 And IID.Data4(3) = &H0 _
            And IID.Data4(4) = &HF8 And IID.Data4(5) = &H75 And IID.Data4(6) = &H7B And IID.Data4(7) = &HF9 Then
            pvObj = Ptr
            IPDCB_AddRef Ptr
            IPDCB_QueryInterface = S_OK
            Exit Function
        End If
    ElseIf IID.Data1 = &H0 And IID.Data2 = &H0 And IID.Data3 = &H0 Then
        If IID.Data4(0) = &HC0 And IID.Data4(1) = &H0 And IID.Data4(2) = &H0 And IID.Data4(3) = &H0 _
            And IID.Data4(4) = &H0 And IID.Data4(5) = &H0 And IID.Data4(6) = &H0 And IID.Data4(7) = &H46 Then
            pvObj = Ptr
            IPDCB_AddRef Ptr
            IPDCB_QueryInterface = S_OK
            Exit Function
        End If
    End If
    IPDCB_QueryInterface = E_NOINTERFACE
End Function

Private Function IPDCB_AddRef(ByVal Ptr As Long) As Long
    CopyMemory IPDCB_AddRef, ByVal UnsignedAdd(Ptr, 4), 4
    IPDCB_AddRef = IPDCB_AddRef + 1
    CopyMemory ByVal UnsignedAdd(Ptr, 4), IPDCB_AddRef, 4
End Function

Private Function IPDCB_Release(ByVal Ptr As Long) As Long
    CopyMemory IPDCB_Release, ByVal UnsignedAdd(Ptr, 4), 4
    IPDCB_Release = IPDCB_Release - 1
    CopyMemory ByVal UnsignedAdd(Ptr, 4), IPDCB_Release, 4
    If IPDCB_Release <= 0 Then CoTaskMemFree Ptr
End Function

Private Function IPDCB_InitDone(ByVal Ptr As Long) As Long
    IPDCB_InitDone = S_FALSE
End Function

Private Function IPDCB_SelectionChange(ByVal Ptr As Long) As Long
    IPDCB_SelectionChange = S_FALSE
End Function

Private Function IPDCB_HandleMessage(ByVal Ptr As Long, ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByRef Result As Long) As Long
    If wMsg = WM_INITDIALOG Then
        Dim lCustData As Long, blnHandled As Boolean
        CopyMemory lCustData, ByVal UnsignedAdd(Ptr, 8), 4
        If lCustData <> 0 Then
            Dim This As IWinSubclass
            Set This = ObjFromPtr(lCustData)
            If Not This Is Nothing Then Call This.WndProc(hDlg, wMsg, wParam, lParam, -5, blnHandled)
        End If
    End If
    IPDCB_HandleMessage = S_FALSE
End Function

Public Function ComCtlsCdlPSDCallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    If wMsg = WM_INITDIALOG Then
        Dim lCustData As Long, blnHandled As Boolean
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 64), 4
        If lCustData <> 0 Then
            Dim This As IWinSubclass
            Set This = ObjFromPtr(lCustData)
            If Not This Is Nothing Then ComCtlsCdlPSDCallbackProc = This.WndProc(hDlg, wMsg, wParam, lParam, -7, blnHandled)
        End If
    End If
End Function

Public Function ComCtlsCdlBIFCallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal lParam As Long, ByVal This As IWinSubclass) As Long
    Dim blnHandled As Boolean
    If Not This Is Nothing Then ComCtlsCdlBIFCallbackProc = This.WndProc(hDlg, wMsg, 0, lParam, -8, blnHandled)
End Function

Public Function ComCtlsCdlFR1CallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    If wMsg = WM_INITDIALOG Then
        Dim lCustData As Long, blnHandled As Boolean
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 28), 4
        If lCustData <> 0 Then
            Dim This As IWinSubclass
            Set This = ObjFromPtr(lCustData)
            If Not This Is Nothing Then This.WndProc hDlg, wMsg, wParam, lParam, -9, blnHandled
        End If
        ' Need to return a nonzero value or else the dialog box will not be shown.
        ComCtlsCdlFR1CallbackProc = 1
    End If
End Function

Public Function ComCtlsCdlFR2CallbackProc(ByVal hDlg As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    If wMsg = WM_INITDIALOG Then
        Dim lCustData As Long, blnHandled As Boolean
        CopyMemory lCustData, ByVal UnsignedAdd(lParam, 28), 4
        If lCustData <> 0 Then
            Dim This As IWinSubclass
            Set This = ObjFromPtr(lCustData)
            If Not This Is Nothing Then This.WndProc hDlg, wMsg, wParam, lParam, -10, blnHandled
        End If
        ' Need to return a nonzero value or else the dialog box will not be shown.
        ComCtlsCdlFR2CallbackProc = 1
    End If
End Function

Public Sub ComCtlsCdlFRAddHook(ByVal hDlg As Long)
    If (CdlFRHookHandle Or CdlFRDialogCount) = 0 Then
        Const WH_GETMESSAGE As Long = 3
        CdlFRHookHandle = SetWindowsHookEx(WH_GETMESSAGE, AddressOf ComCtlsCdlFRHookProc, 0, App.ThreadID)
        ReDim CdlFRDialogHandle(0) As Long
        CdlFRDialogHandle(0) = hDlg
    Else
        ReDim Preserve CdlFRDialogHandle(0 To CdlFRDialogCount) As Long
        CdlFRDialogHandle(CdlFRDialogCount) = hDlg
    End If
    CdlFRDialogCount = CdlFRDialogCount + 1
End Sub

Public Sub ComCtlsCdlFRReleaseHook(ByVal hDlg As Long)
    If CdlFRDialogCount <= 0 Then Exit Sub
    CdlFRDialogCount = CdlFRDialogCount - 1
    If CdlFRDialogCount = 0 And CdlFRHookHandle <> 0 Then
        UnhookWindowsHookEx CdlFRHookHandle
        CdlFRHookHandle = 0
        Erase CdlFRDialogHandle()
    ElseIf CdlFRDialogCount > 0 Then
        Dim i As Long
        For i = 0 To CdlFRDialogCount
            If CdlFRDialogHandle(i) = hDlg And i < CdlFRDialogCount Then
                CdlFRDialogHandle(i) = CdlFRDialogHandle(i + 1)
            End If
        Next i
        ReDim Preserve CdlFRDialogHandle(0 To CdlFRDialogCount - 1) As Long
    End If
End Sub

Private Function ComCtlsCdlFRHookProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Const HC_ACTION As Long = 0, PM_REMOVE As Long = &H1
    Const WM_KEYFIRST As Long = &H100, WM_KEYLAST As Long = &H108, WM_NULL As Long = &H0
    If nCode >= HC_ACTION And wParam = PM_REMOVE Then
        Dim Msg As TMSG
        CopyMemory Msg, ByVal lParam, LenB(Msg)
        If Msg.Message >= WM_KEYFIRST And Msg.Message <= WM_KEYLAST Then
            If CdlFRDialogCount > 0 Then
                Dim i As Long
                For i = 0 To CdlFRDialogCount - 1
                    If IsDialogMessage(CdlFRDialogHandle(i), Msg) <> 0 Then
                        Msg.Message = WM_NULL
                        Msg.wParam = 0
                        Msg.lParam = 0
                        CopyMemory ByVal lParam, Msg, LenB(Msg)
                        Exit For
                    End If
                Next i
            End If
        End If
    End If
    ComCtlsCdlFRHookProc = CallNextHookEx(CdlFRHookHandle, nCode, wParam, lParam)
End Function

Private Function ObjFromPtr(ByVal ObjectPointer As Long) As IWinSubclass
    If ObjectPointer <> 0 Then PtrToObj ObjFromPtr, ObjectPointer
End Function

Private Function ProcPtr(ByVal Address As Long) As Long
    ProcPtr = Address
End Function

Private Function UnsignedAdd(ByVal Start As Long, ByVal Incr As Long) As Long
    UnsignedAdd = ((Start Xor &H80000000) + Incr) Xor &H80000000
End Function
